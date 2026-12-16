"""Interactive HTTP Studio workbench for OpenPPT dual-flagship controllable composition and brief compilation."""
from __future__ import annotations

import ast
import base64
import hashlib
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import importlib
import inspect
import json
import mimetypes
from pathlib import Path
import re
import sys
import tempfile
import threading
import time
from typing import Any
from urllib.parse import parse_qs, unquote, urlparse

from .components.registry import list_components, render_visual_component
from .engines.composer import build_deck
from .ir import CHART_TYPES_ALL
from .library.loader import load_motifs_index, load_priors
from .palettes import PALETTES
from .rewriter import extract_slot_contract, rewrite_deck_in_place
from .scene_bank.cool_bank import SCENE_LABELS_ZH
from .vault.credentials import get_cache_root

_MAX_POST_BODY_BYTES = 10_000_000
_MAX_UPLOAD_BODY_BYTES = 65_000_000

_DEV_PKG_DIR = Path(__file__).resolve().parent
_DEV_REPO_ROOT = _DEV_PKG_DIR.parent.parent if (_DEV_PKG_DIR.parent.parent / "src" / "openppt").is_dir() else _DEV_PKG_DIR
_LOCAL_DEV_STATE_FALLBACK: dict[str, Any] = {}


def _scan_py_snapshots() -> dict[str, tuple[int, int]]:
    snap: dict[str, tuple[int, int]] = {}
    if not _DEV_PKG_DIR.is_dir():
        return snap
    for p in _DEV_PKG_DIR.rglob("*.py"):
        if "__pycache__" in p.parts:
            continue
        try:
            st = p.stat()
        except OSError:
            continue
        snap[str(p.resolve())] = (int(st.st_mtime_ns), int(st.st_size))
    return snap


def _get_dev_state() -> dict[str, Any]:
    parent_mod = sys.modules.get(__package__) if __package__ else None
    holder = parent_mod.__dict__ if parent_mod is not None else _LOCAL_DEV_STATE_FALLBACK
    st = holder.get("_STUDIO_DEV_STATE")
    if isinstance(st, dict) and "lock" in st:
        return st
    now = time.time()
    init_mtimes = _scan_py_snapshots()
    st = {
        "lock": threading.RLock(),
        "boot_time": now,
        "last_scan_at": now,
        "reload_generation": 1,
        "mtimes": init_mtimes,
        "compile_state": "ok",
        "compile_detail": "",
        "reload_events": [
            {
                "generation": 1,
                "time": time.strftime("%H:%M:%S", time.localtime(now)),
                "files": ["studio.py (live boot)"],
            }
        ],
    }
    holder["_STUDIO_DEV_STATE"] = st
    return st


def _module_name_from_py(abs_path: Path) -> str | None:
    try:
        rel = abs_path.resolve().relative_to(_DEV_PKG_DIR.resolve())
    except ValueError:
        return None
    parts = list(rel.parts)
    if not parts or not parts[-1].endswith(".py"):
        return None
    if parts[-1] == "__init__.py":
        parts = parts[:-1]
    else:
        parts[-1] = parts[-1][:-3]
    pkg_base = __package__ or "openppt"
    if not parts:
        return None
    return ".".join([pkg_base, *parts])


def _rel_display_path(p: Path) -> str:
    for base in (_DEV_REPO_ROOT, _DEV_PKG_DIR):
        try:
            return p.resolve().relative_to(base.resolve()).as_posix()
        except ValueError:
            continue
    return p.name


def _sync_hot_reload(hot_reload: bool = True) -> dict[str, Any]:
    st = _get_dev_state()
    if not hot_reload:
        return st
    lock = st["lock"]
    with lock:
        now = time.time()
        if (now - float(st.get("last_scan_at", 0.0))) < 0.40:
            return st
        st["last_scan_at"] = now
        cur = _scan_py_snapshots()
        prev = st.get("mtimes") or {}
        changed_paths = [
            Path(fp)
            for fp, meta in cur.items()
            if prev.get(fp) != meta
        ]
        if not changed_paths:
            return st

        for cp in changed_paths:
            rel_s = _rel_display_path(cp)
            try:
                src_txt = cp.read_text(encoding="utf-8")
                ast.parse(src_txt, filename=str(cp))
            except (SyntaxError, OSError, UnicodeDecodeError) as exc:
                st["compile_state"] = "syntax_pending"
                st["compile_detail"] = f"{rel_s}: {exc}"
                return st

        reload_targets: list[str] = []
        for cp in changed_paths:
            mname = _module_name_from_py(cp)
            if mname and mname in sys.modules and sys.modules[mname] is not None and mname not in reload_targets:
                reload_targets.append(mname)
        reload_targets.sort(key=lambda m: (m == __name__, -m.count("."), m))

        for mname in reload_targets:
            mod = sys.modules.get(mname)
            if mod is None:
                continue
            try:
                importlib.reload(mod)
            except Exception as exc:
                st["compile_state"] = "syntax_pending"
                st["compile_detail"] = f"{mname}: {exc}"
                return st

        st["mtimes"] = cur
        st["compile_state"] = "ok"
        st["compile_detail"] = ""
        st["reload_generation"] = int(st.get("reload_generation", 1)) + 1
        events = list(st.get("reload_events") or [])
        events.insert(
            0,
            {
                "generation": st["reload_generation"],
                "time": time.strftime("%H:%M:%S", time.localtime(now)),
                "files": [_rel_display_path(cp) for cp in changed_paths[:8]],
            },
        )
        st["reload_events"] = events[:20]
    return st


def _sync_and_resolve_studio_module(hot_reload: bool = True) -> Any:
    _sync_hot_reload(hot_reload)
    return sys.modules.get(__name__) or sys.modules[__name__]


def _collect_recent_files(limit: int = 12) -> list[dict[str, Any]]:
    now = time.time()
    candidates: list[Path] = []
    if _DEV_PKG_DIR.is_dir():
        candidates.extend(p for p in _DEV_PKG_DIR.rglob("*.py") if "__pycache__" not in p.parts)
    tests_dir = _DEV_REPO_ROOT / "tests"
    if tests_dir.is_dir():
        candidates.extend(p for p in tests_dir.glob("*.py") if "__pycache__" not in p.parts)
    for extra_name in ("SKILL.md", "README.md"):
        ep = _DEV_REPO_ROOT / extra_name
        if ep.is_file():
            candidates.append(ep)

    rows: list[tuple[int, dict[str, Any]]] = []
    for p in candidates:
        try:
            stat = p.stat()
        except OSError:
            continue
        m_sec = stat.st_mtime
        rows.append(
            (
                int(stat.st_mtime_ns),
                {
                    "path": _rel_display_path(p),
                    "mtime_hms": time.strftime("%H:%M:%S", time.localtime(m_sec)),
                    "age_sec": max(0, int(now - m_sec)),
                    "size_kb": round(stat.st_size / 1024.0, 1),
                },
            )
        )
    rows.sort(key=lambda item: item[0], reverse=True)
    return [item[1] for item in rows[:limit]]


def _read_codex_session_summary() -> dict[str, Any] | None:
    session_dir = _DEV_REPO_ROOT.parent / "outputs" / "codex_long_session"
    state_p = session_dir / "session_state.json"
    if not state_p.is_file():
        return None
    try:
        raw = json.loads(state_p.read_text(encoding="utf-8"))
        history = list(raw.get("history") or [])
        last_tag = str(history[-1].get("tag") or "") if history else ""
        active_running = False
        now = time.time()
        for ev in session_dir.glob("turn*_events.jsonl"):
            tag = ev.stem.replace("_events", "")
            reply_p = session_dir / f"{tag}_reply.md"
            if not reply_p.exists():
                try:
                    if (now - ev.stat().st_mtime) < 600.0:
                        active_running = True
                except OSError:
                    pass
        return {
            "session_id": str(raw.get("session_id") or ""),
            "turns_completed": len(history),
            "last_tag": last_tag,
            "active_turn_running": active_running,
        }
    except Exception:
        return None


def _get_dev_status_payload(hot_reload: bool = True) -> dict[str, Any]:
    st = _get_dev_state()
    mtimes = st.get("mtimes") or {}
    backend_seed = "|".join(f"{k}:{v[0]}:{v[1]}" for k, v in sorted(mtimes.items()))
    backend_sig = hashlib.sha1(backend_seed.encode("utf-8")).hexdigest()[:12]
    ui_sig = hashlib.sha1(_STUDIO_HTML.encode("utf-8")).hexdigest()[:12]
    return {
        "hot_reload": bool(hot_reload),
        "compile_state": str(st.get("compile_state") or "ok"),
        "compile_detail": str(st.get("compile_detail") or ""),
        "reload_generation": int(st.get("reload_generation") or 1),
        "ui_signature": ui_sig,
        "backend_signature": backend_sig,
        "server_time": time.strftime("%H:%M:%S"),
        "uptime_sec": max(0, int(time.time() - float(st.get("boot_time") or time.time()))),
        "recent_files": _collect_recent_files(limit=12),
        "reload_events": list(st.get("reload_events") or [])[:12],
        "codex_session": _read_codex_session_summary(),
        "web_dist_ready": (_DEV_REPO_ROOT / "web" / "dist" / "index.html").is_file(),
    }


def _fonts_cache_dir() -> Path:
    return get_cache_root() / "ms_cool" / "fonts"


def _handle_fonts_manifest(req: BaseHTTPRequestHandler) -> None:
    fonts_dir = _fonts_cache_dir()
    manifest_p = fonts_dir / "FONTS_MANIFEST.json"
    out_items: list[dict[str, Any]] = []
    seen_files: set[str] = set()
    weight_map = {"Thin": 200, "Light": 300, "Regular": 400, "Medium": 500, "SemiBold": 600, "Semibold": 600, "Bold": 700, "Heavy": 900, "Black": 900}

    if manifest_p.is_file():
        try:
            raw = json.loads(manifest_p.read_text(encoding="utf-8"))
            for item in raw.get("fonts") or []:
                fname = Path(str(item.get("file") or "")).name
                if not fname:
                    continue
                fpath = fonts_dir / fname
                if not fpath.is_file():
                    continue
                seen_files.add(fname)
                style_str = str(item.get("ttf_style") or "Regular")
                family = str(item.get("pptx_whitelist_name") or item.get("ttf_family") or fpath.stem).strip()
                ttf_family = str(item.get("ttf_family") or family).strip()
                aliases = []
                for cand in (family, ttf_family, fpath.stem):
                    if cand and cand not in aliases:
                        aliases.append(cand)
                out_items.append({
                    "font_id": fname,
                    "file": fname,
                    "family": family,
                    "aliases": aliases,
                    "weight": weight_map.get(style_str, 400),
                    "italic": "italic" in style_str.lower() or "oblique" in style_str.lower(),
                    "format": "otf" if fpath.suffix.lower() == ".otf" else "ttf",
                    "bytes": fpath.stat().st_size,
                })
        except Exception:
            pass

    if fonts_dir.is_dir():
        for fpath in sorted(fonts_dir.iterdir()):
            if not fpath.is_file() or fpath.suffix.lower() not in (".ttf", ".otf"):
                continue
            if fpath.name in seen_files:
                continue
            out_items.append({
                "font_id": fpath.name,
                "file": fpath.name,
                "family": fpath.stem,
                "aliases": [fpath.stem],
                "weight": 400,
                "italic": False,
                "format": "otf" if fpath.suffix.lower() == ".otf" else "ttf",
                "bytes": fpath.stat().st_size,
            })

    _send_json(req, HTTPStatus.OK, {"fonts": out_items, "count": len(out_items)})


def _handle_font_file(req: BaseHTTPRequestHandler, raw_name: str) -> None:
    clean_name = unquote(raw_name).strip()
    if not clean_name or Path(clean_name).name != clean_name or Path(clean_name).suffix.lower() not in (".ttf", ".otf"):
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": "Invalid font filename"})
        return
    fonts_dir = _fonts_cache_dir().resolve()
    target = (fonts_dir / clean_name).resolve()
    if target.parent != fonts_dir or not target.is_file():
        _send_json(req, HTTPStatus.NOT_FOUND, {"error": f"Font file not found: {clean_name}"})
        return
    ctype = "font/otf" if target.suffix.lower() == ".otf" else "font/ttf"
    _send_bytes(req, HTTPStatus.OK, ctype, target.read_bytes(), cache_control="public, max-age=86400")


def _serve_web_dist_file(req: BaseHTTPRequestHandler, rel_path: str) -> bool:
    dist_dir = (_DEV_REPO_ROOT / "web" / "dist").resolve()
    if not dist_dir.is_dir():
        return False
    clean_rel = unquote(rel_path).lstrip("/") or "index.html"
    target = (dist_dir / clean_rel).resolve()
    try:
        target.relative_to(dist_dir)
    except ValueError:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": "Invalid path"})
        return True
    if not target.is_file():
        return False
    suf = target.suffix.lower()
    if suf == ".html":
        ctype = "text/html; charset=utf-8"
        cc = "no-store, max-age=0"
    elif suf == ".js":
        ctype = "application/javascript; charset=utf-8"
        cc = "public, max-age=300"
    elif suf == ".css":
        ctype = "text/css; charset=utf-8"
        cc = "public, max-age=300"
    elif suf == ".wasm":
        ctype = "application/wasm"
        cc = "public, max-age=86400"
    elif suf in (".ttf", ".otf"):
        ctype = "font/otf" if suf == ".otf" else "font/ttf"
        cc = "public, max-age=86400"
    else:
        guessed, _ = mimetypes.guess_type(str(target))
        ctype = guessed or "application/octet-stream"
        cc = "public, max-age=300"
    _send_bytes(req, HTTPStatus.OK, ctype, target.read_bytes(), cache_control=cc)
    return True


def render_studio_html() -> str:
    """Return the current live Studio workbench HTML string."""
    return _STUDIO_HTML

_FALLBACK_FONTS: tuple[dict[str, str], ...] = (
    {"name": "优设标题黑", "file": "YouSheBiaoTiHei.ttf", "family": "YouSheBiaoTiHei", "style": "Regular", "role": "display"},
    {"name": "演示镇魂行楷", "file": "SlideTownsoul-Regular.ttf", "family": "SlideTownsoul", "style": "Regular", "role": "hero_brush"},
    {"name": "演示夏行楷", "file": "SlideXiaXingKai-Regular.ttf", "family": "Slidexiaxing", "style": "Regular", "role": "hero_brush"},
    {"name": "创客贴金刚体", "file": "CKTKingKong.ttf", "family": "CKTKingKong", "style": "Bold", "role": "display"},
    {"name": "HarmonyOS Sans SC", "file": "HarmonyOS_SansSC_Regular.ttf", "family": "HarmonyOS Sans SC", "style": "Regular", "role": "body"},
    {"name": "HarmonyOS Sans SC Medium", "file": "HarmonyOS_SansSC_Medium.ttf", "family": "HarmonyOS Sans SC", "style": "Medium", "role": "body_bold"},
    {"name": "HarmonyOS Sans SC Bold", "file": "HarmonyOS_SansSC_Bold.ttf", "family": "HarmonyOS Sans SC", "style": "Bold", "role": "heading"},
    {"name": "HarmonyOS Sans SC Black", "file": "HarmonyOS_SansSC_Black.ttf", "family": "HarmonyOS Sans SC", "style": "Black", "role": "display"},
    {"name": "OPPOSans R", "file": "OPPOSans-R.ttf", "family": "OPPOSans", "style": "Regular", "role": "body"},
    {"name": "OPPOSans M", "file": "OPPOSans-M.ttf", "family": "OPPOSans", "style": "Medium", "role": "body_bold"},
    {"name": "OPPOSans B", "file": "OPPOSans-B.ttf", "family": "OPPOSans", "style": "Bold", "role": "heading"},
    {"name": "OPPOSans H", "file": "OPPOSans-H.ttf", "family": "OPPOSans", "style": "Heavy", "role": "display"},
    {"name": "Alibaba PuHuiTi R", "file": "Alibaba-PuHuiTi-R.ttf", "family": "Alibaba PuHuiTi", "style": "Regular", "role": "body"},
    {"name": "Alibaba PuHuiTi M", "file": "Alibaba-PuHuiTi-M.ttf", "family": "Alibaba PuHuiTi", "style": "Medium", "role": "body_bold"},
    {"name": "阿里巴巴普惠体 B", "file": "Alibaba-PuHuiTi-B.ttf", "family": "Alibaba PuHuiTi", "style": "Bold", "role": "heading"},
    {"name": "Noto Serif SC", "file": "NotoSerifSC-Regular.ttf", "family": "Noto Serif SC", "style": "Regular", "role": "heading"},
    {"name": "Noto Serif SC Bold", "file": "NotoSerifSC-Bold.ttf", "family": "Noto Serif SC", "style": "Bold", "role": "display"},
    {"name": "Source Han Serif SC Heavy", "file": "SourceHanSerifSC-Heavy.ttf", "family": "Source Han Serif SC", "style": "Heavy", "role": "display"},
    {"name": "Bebas Neue", "file": "BebasNeue-Regular.ttf", "family": "Bebas Neue", "style": "Regular", "role": "metric"},
    {"name": "Roboto", "file": "Roboto-Regular.ttf", "family": "Roboto", "style": "Regular", "role": "body_latin"},
    {"name": "Roboto Bold", "file": "Roboto-Bold.ttf", "family": "Roboto", "style": "Bold", "role": "heading_latin"},
    {"name": "得意黑", "file": "SmileySans-Oblique.ttf", "family": "Smiley Sans", "style": "Oblique", "role": "display"},
    {"name": "Carlito", "file": "Carlito-Regular.ttf", "family": "Carlito", "style": "Regular", "role": "body_latin"},
    {"name": "Caladea", "file": "Caladea-Regular.ttf", "family": "Caladea", "style": "Regular", "role": "heading_latin"},
)


def _strip_middle_dots(text: str) -> str:
    return (
        text.replace(chr(0xB7), " | ")
        .replace(chr(0x30FB), " | ")
        .replace(chr(0xFF65), " | ")
    )


def _try_import_control() -> Any | None:
    """Lazily import `openppt.control` (or its submodules) so `studio.py` stays standalone-safe."""
    try:
        from . import control

        if hasattr(control, "list_catalog_decks") or hasattr(control, "draft_controllable_recipe"):
            return control
    except (ImportError, ModuleNotFoundError):
        pass
    try:
        from .control import catalog

        return catalog
    except (ImportError, ModuleNotFoundError):
        return None


def _resolve_control_fn(name: str) -> Any | None:
    """Resolve a control function lazily from `openppt.control` or `openppt.control.{catalog,recipe}`."""
    try:
        from . import control

        if hasattr(control, name):
            return getattr(control, name)
    except (ImportError, ModuleNotFoundError):
        pass
    for subname in ("catalog", "recipe_composer", "recipe"):
        try:
            mod = __import__(f"{__package__}.control.{subname}", fromlist=[name])
            if hasattr(mod, name):
                return getattr(mod, name)
        except (ImportError, ModuleNotFoundError):
            continue
    return None


def _call_compat(fn: Any, *args: Any, **kwargs: Any) -> Any:
    """Invoke `fn` passing only accepted keyword parameters with minor alias handling."""
    try:
        sig = inspect.signature(fn)
    except (TypeError, ValueError):
        return fn(*args, **kwargs)
    params = sig.parameters
    has_var_kw = any(p.kind == inspect.Parameter.VAR_KEYWORD for p in params.values())
    if has_var_kw:
        return fn(*args, **kwargs)
    accepted: dict[str, Any] = {}
    for key, val in kwargs.items():
        if key in params:
            accepted[key] = val
        elif key == "query" and "q" in params and "q" not in accepted:
            accepted["q"] = val
        elif key == "q" and "query" in params and "query" not in accepted:
            accepted["query"] = val
        elif key == "recipe_spec" and "recipe" in params and "recipe" not in accepted:
            accepted["recipe"] = val
        elif key == "out_pptx" and "output_path" in params and "output_path" not in accepted:
            accepted["output_path"] = val
    return fn(*args, **accepted)


def _clean_opt_str(raw: str | None, *, ignore_all: bool = True) -> str | None:
    if raw is None:
        return None
    s = str(raw).strip()
    if not s:
        return None
    if ignore_all and s.lower() == "all":
        return None
    return s


def _parse_opt_bool(raw: str | None) -> bool | None:
    if raw is None or not str(raw).strip():
        return None
    low = str(raw).strip().lower()
    if low in ("1", "true", "yes", "on"):
        return True
    if low in ("0", "false", "no", "off"):
        return False
    raise ValueError(f"Invalid boolean parameter: {raw!r}")


def _parse_opt_int(raw: str | None, default: int, *, min_val: int = 1, max_val: int = 500) -> int:
    if raw is None or not str(raw).strip():
        return default
    val = int(str(raw).strip())
    return max(min_val, min(max_val, val))


def _fallback_catalog_fonts() -> list[dict[str, Any]]:
    try:
        manifest_path = get_cache_root() / "ms_cool" / "fonts" / "FONTS_MANIFEST.json"
        if manifest_path.is_file():
            data = json.loads(manifest_path.read_text(encoding="utf-8"))
            fonts = []
            for item in data.get("fonts") or []:
                name = str(item.get("pptx_whitelist_name") or item.get("ttf_family") or item.get("file") or "").strip()
                if not name:
                    continue
                fonts.append({
                    "name": _strip_middle_dots(name),
                    "file": str(item.get("file") or ""),
                    "family": str(item.get("ttf_family") or name),
                    "style": str(item.get("ttf_style") or "Regular"),
                    "license": _strip_middle_dots(str(item.get("license") or "")),
                })
            if fonts:
                return fonts
    except Exception:
        pass
    return [dict(item) for item in _FALLBACK_FONTS]


def _get_catalog_fonts_payload() -> tuple[Any, int]:
    fn = _resolve_control_fn("list_catalog_fonts")
    if fn is not None:
        raw = fn()
        if isinstance(raw, dict):
            items = raw.get("fonts") or []
            return raw, len(items)
        if isinstance(raw, list):
            return {"fonts": raw, "count": len(raw)}, len(raw)
    fallback = _fallback_catalog_fonts()
    return {"fonts": fallback, "count": len(fallback), "source": "builtin"}, len(fallback)


def _get_catalog_palettes_payload() -> Any:
    fn = _resolve_control_fn("list_catalog_palettes")
    if fn is not None:
        raw = fn()
        if isinstance(raw, dict):
            return raw
        if isinstance(raw, list):
            return {"palettes": raw, "count": len(raw)}
    items = [
        {
            "name": k,
            "mode": v.mode,
            "stage_bg": v.stage_bg,
            "primary": v.primary,
            "accent": v.accent,
            "highlight": v.highlight,
        }
        for k, v in PALETTES.items()
    ]
    return {"palettes": items, "count": len(items)}


def _coerce_str_list(val: Any) -> list[str] | None:
    if val is None:
        return None
    if isinstance(val, list):
        cleaned = [str(x).strip() for x in val if str(x).strip()]
        return cleaned or None
    if isinstance(val, str):
        cleaned = [x.strip() for x in re.split(r"[,;\n]+", val) if x.strip()]
        return cleaned or None
    raise ValueError("Expected list or delimited string")


def _materialize_byot_path(body: dict[str, Any]) -> Path:
    raw_path = str(body.get("pptx_path") or "").strip()
    if raw_path:
        return Path(raw_path)
    raw_b64 = str(body.get("data_b64") or body.get("pptx_base64") or "").strip()
    if not raw_b64:
        raise ValueError("Missing required field: pptx_path")
    if "," in raw_b64 and raw_b64.startswith("data:"):
        raw_b64 = raw_b64.split(",", 1)[1]
    blob = base64.b64decode(raw_b64, validate=True)
    if len(blob) < 4 or blob[:2] != b"PK":
        raise ValueError("Uploaded payload is not a valid .pptx archive")
    fname = Path(str(body.get("filename") or "custom_template.pptx")).name
    safe_name = re.sub(r"[^A-Za-z0-9._\-\u4e00-\u9fff]+", "_", fname) or "custom_template.pptx"
    if not safe_name.lower().endswith(".pptx"):
        safe_name += ".pptx"
    upload_dir = get_cache_root() / "byot_uploads"
    upload_dir.mkdir(parents=True, exist_ok=True)
    dest = upload_dir / safe_name
    dest.write_bytes(blob)
    return dest


_STUDIO_HTML = r"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width,initial-scale=1" />
<title>OpenPPT Studio | Dual-Flagship Controllable Workbench</title>
<style>
  :root {
    --bg: #070c17;
    --panel: #0e1628;
    --panel2: #121d33;
    --card: #16233d;
    --border: #243451;
    --fg: #f8fafc;
    --muted: #94a3b8;
    --acc: #38bdf8;
    --acc2: #22d3ee;
    --ok: #34d399;
    --warn: #fbbf24;
    --err: #fb7185;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    font-family: system-ui, -apple-system, "Segoe UI", "Microsoft YaHei", sans-serif;
    background: radial-gradient(circle at top right, #0f1f3d 0%, var(--bg) 55%);
    color: var(--fg);
    min-height: 100vh;
  }
  header {
    position: sticky;
    top: 0;
    z-index: 30;
    background: rgba(7, 12, 23, 0.94);
    backdrop-filter: blur(10px);
    border-bottom: 1px solid var(--border);
    padding: 10px 18px;
    display: flex;
    flex-wrap: wrap;
    gap: 12px;
    justify-content: space-between;
    align-items: center;
  }
  .brand { display: flex; align-items: center; gap: 10px; }
  .logo {
    background: linear-gradient(135deg, #0ea5e9, #22d3ee);
    color: #031120;
    font-weight: 800;
    font-size: 12px;
    letter-spacing: 0.08em;
    padding: 5px 9px;
    border-radius: 6px;
  }
  .sub { color: var(--muted); font-size: 12px; }
  .tabs { display: flex; gap: 6px; background: var(--panel); padding: 4px; border-radius: 10px; border: 1px solid var(--border); }
  .tab {
    background: transparent;
    color: var(--muted);
    border: none;
    border-radius: 7px;
    padding: 7px 12px;
    font-size: 12px;
    font-weight: 700;
    cursor: pointer;
    margin: 0;
  }
  .tab.active { background: var(--acc); color: #041222; }
  .stats-pill {
    font-size: 12px;
    color: var(--muted);
    background: var(--panel);
    border: 1px solid var(--border);
    padding: 6px 10px;
    border-radius: 8px;
  }
  .track-view { display: none; padding: 14px 18px 24px; }
  .track-view.active { display: block; }
  .workbench-grid {
    display: grid;
    grid-template-columns: 375px minmax(420px, 1fr) 355px;
    gap: 14px;
    align-items: start;
  }
  @media (max-width: 1280px) {
    .workbench-grid { grid-template-columns: 1fr; }
  }
  .pane {
    min-width: 0;
    background: var(--panel);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 13px;
    display: flex;
    flex-direction: column;
    gap: 11px;
  }
  .pane-title {
    margin: 0;
    font-size: 14px;
    font-weight: 700;
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding-bottom: 8px;
    border-bottom: 1px solid var(--border);
  }
  .section-box {
    background: var(--panel2);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 10px;
  }
  .section-label {
    font-size: 11px;
    font-weight: 700;
    letter-spacing: 0.04em;
    color: var(--acc2);
    margin-bottom: 7px;
    text-transform: uppercase;
  }
  label { display: block; font-size: 11px; color: var(--muted); margin-bottom: 4px; }
  input[type="text"], input[type="number"], select, textarea {
    width: 100%;
    background: #060b16;
    color: var(--fg);
    border: 1px solid var(--border);
    border-radius: 7px;
    padding: 7px 9px;
    font-size: 12px;
    font-family: inherit;
  }
  textarea.mono {
    font-family: ui-monospace, "Cascadia Code", Consolas, monospace;
    font-size: 12px;
  }
  .row { display: flex; gap: 8px; align-items: center; }
  .row > * { flex: 1; }
  .grid2 { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }
  .btn {
    background: var(--acc);
    color: #031120;
    border: none;
    border-radius: 7px;
    padding: 7px 11px;
    font-size: 12px;
    font-weight: 700;
    cursor: pointer;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 5px;
    white-space: nowrap;
  }
  .btn:hover { filter: brightness(1.08); }
  .btn.sec { background: #1e293b; color: var(--fg); border: 1px solid var(--border); }
  .btn.ok { background: var(--ok); color: #042016; }
  .btn.warn { background: var(--warn); color: #241502; }
  .btn.sm { padding: 4px 8px; font-size: 11px; border-radius: 6px; }
  .btn.xs { padding: 3px 7px; font-size: 11px; border-radius: 5px; }
  .pill {
    display: inline-flex;
    align-items: center;
    padding: 2px 7px;
    border-radius: 999px;
    font-size: 10px;
    font-weight: 700;
    border: 1px solid var(--border);
    background: #0b1426;
    color: var(--muted);
  }
  .pill.pinned { background: rgba(251, 191, 36, 0.14); color: var(--warn); border-color: rgba(251, 191, 36, 0.4); }
  .pill.auto { background: rgba(56, 189, 248, 0.12); color: var(--acc); border-color: rgba(56, 189, 248, 0.35); }
  .pill.ok { background: rgba(52, 211, 153, 0.12); color: var(--ok); border-color: rgba(52, 211, 153, 0.4); }
  .dropzone {
    border: 1.5px dashed rgba(56, 189, 248, 0.5);
    border-radius: 9px;
    background: rgba(10, 20, 40, 0.72);
    padding: 12px 10px;
    text-align: center;
    cursor: pointer;
    transition: border-color 0.15s, background 0.15s;
  }
  .dropzone.dragover {
    border-color: var(--ok);
    background: rgba(52, 211, 153, 0.12);
  }
  .dropzone-title { font-size: 12px; font-weight: 700; color: var(--fg); }
  .dropzone-sub { font-size: 11px; color: var(--muted); margin-top: 3px; }
  .upload-result {
    margin-top: 8px;
    padding: 9px;
    border-radius: 8px;
    background: #0a1426;
    border: 1px solid rgba(52, 211, 153, 0.4);
    display: none;
    flex-direction: column;
    gap: 7px;
  }
  .upload-result.visible { display: flex; }
  .theme-chip {
    display: inline-flex;
    align-items: center;
    gap: 4px;
    padding: 2px 6px;
    border-radius: 5px;
    background: #0f1b33;
    border: 1px solid var(--border);
    font-size: 10px;
    color: var(--muted);
  }
  .gallery-list {
    display: flex;
    flex-direction: column;
    gap: 10px;
    max-height: 620px;
    overflow-y: auto;
    padding-right: 3px;
  }
  .gal-card {
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 9px;
    padding: 8px;
    display: flex;
    flex-direction: column;
    gap: 6px;
  }
  .svg-frame {
    width: 100%;
    aspect-ratio: 16 / 9;
    background: #050a14;
    border: 1px solid var(--border);
    border-radius: 6px;
    overflow: hidden;
    display: flex;
    align-items: center;
    justify-content: center;
  }
  .svg-frame img { width: 100%; height: 100%; object-fit: contain; display: block; }
  .gal-meta { font-size: 11px; color: var(--muted); display: flex; justify-content: space-between; gap: 6px; }
  .gal-title { font-size: 12px; font-weight: 700; color: var(--fg); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .gal-actions { display: flex; gap: 5px; flex-wrap: wrap; }
  .outline-list {
    display: flex;
    flex-direction: column;
    gap: 8px;
    max-height: 410px;
    overflow-y: auto;
    padding-right: 3px;
  }
  .outline-item {
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 9px;
    padding: 8px;
    cursor: pointer;
    transition: border-color 0.15s;
  }
  .outline-item.selected { border-color: var(--acc); box-shadow: 0 0 0 1px rgba(56, 189, 248, 0.35); }
  #slideSlotEditor { scroll-margin-top: 90px; }
  .slot-heading { display:flex; align-items:center; flex-wrap:wrap; gap:6px 12px; }
  #loadSlots[hidden] { display:none; }
  .slot-heading h4 { margin:0; font-size:14px; }
  .slot-heading button { margin-left:auto; }
  .slot-status { font-size:12px; color:var(--muted); line-height:1.6; margin-top:5px; }
  #slotFields { max-height:min(48vh, 440px); overflow-y:auto; margin-top:6px; }
  #slotFields:empty { display:none; }
  .slot-field { padding:4px 5px 8px; }
  .slot-field label { display:flex; align-items:center; gap:6px; margin:0; color:var(--fg); font-size:12px; }
  .slot-field code { color:var(--muted); font-size:11px; }
  .slot-field button { margin-left:auto; padding:4px; color:var(--acc); background:none; border:0; cursor:pointer; }
  .slot-field button:disabled { visibility:hidden; }
  .slot-field :is(input, textarea) { font-size:14px; line-height:1.5; resize:vertical; }
  .slot-field.changed :is(input, textarea) { border-color:var(--ok); }
  #slideSlotEditor :focus-visible { outline:2px solid var(--acc); outline-offset:2px; }
  #anchorBadge { max-width:50%; overflow-wrap:anywhere; }
  @media (max-width: 640px) {
    #trackB { padding:10px; }
    #trackB .row, .outline-head, .pane-title { flex-wrap:wrap; }
    #trackB .row > *, #trackB .grid2 > * { min-width:0; }
    #trackB .btn { white-space:normal; overflow-wrap:anywhere; }
    #trackB main .grid2 { grid-template-columns:minmax(0, 1fr); }
    .outline-head > div:last-child { width:100%; }
    #slideSlotEditor { scroll-margin-top:160px; }
    .slot-field :is(input, textarea) { font-size:16px; }
  }
  .outline-head { display: flex; gap: 8px; align-items: center; }
  .thumb-mini {
    width: 84px;
    height: 48px;
    flex: 0 0 84px;
    border-radius: 5px;
    background: #050a14;
    border: 1px solid var(--border);
    overflow: hidden;
  }
  .thumb-mini img { width: 100%; height: 100%; object-fit: cover; display: block; }
  .alt-strip {
    margin-top: 8px;
    padding-top: 8px;
    border-top: 1px dashed var(--border);
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 6px;
  }
  .alt-card {
    background: #0a1324;
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 4px;
    cursor: pointer;
    font-size: 10px;
  }
  .alt-card:hover { border-color: var(--acc); }
  .pal-grid {
    display: grid;
    grid-template-columns: repeat(2, 1fr);
    gap: 6px;
    max-height: 245px;
    overflow-y: auto;
  }
  .pal-item {
    border: 1px solid var(--border);
    border-radius: 7px;
    padding: 6px;
    font-size: 11px;
    background: #0b1426;
    cursor: pointer;
  }
  .pal-item.active { border-color: var(--acc); background: #10203d; }
  .swatches { display: flex; gap: 4px; margin-top: 4px; flex-wrap: wrap; }
  .sw { width: 15px; height: 15px; border-radius: 4px; border: 1px solid rgba(255, 255, 255, 0.22); display: inline-block; }
  .color-pick-row { display: flex; align-items: center; gap: 6px; }
  input[type="color"] {
    width: 34px;
    height: 28px;
    border: 1px solid var(--border);
    border-radius: 6px;
    background: #060b16;
    padding: 1px;
    cursor: pointer;
  }
  .comp-preview-box {
    background: #050a14;
    border: 1px solid var(--border);
    border-radius: 8px;
    min-height: 180px;
    display: flex;
    align-items: center;
    justify-content: center;
    overflow: hidden;
  }
  .comp-preview-box img { width: 100%; height: auto; display: block; }
  pre.out-box {
    background: #050a14;
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 9px;
    font-size: 11px;
    color: var(--muted);
    max-height: 220px;
    overflow: auto;
    white-space: pre-wrap;
    margin: 0;
  }
  .check-line { display: flex; align-items: center; gap: 6px; font-size: 12px; color: var(--fg); cursor: pointer; }
  .check-line input { width: auto; }
  .auto-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; max-width: 1200px; margin: 0 auto; }
  @media (max-width: 900px) { .auto-grid { grid-template-columns: 1fr; } }
  .status-line { font-size: 11px; color: var(--acc2); min-height: 16px; }
  .dev-pill {
    display: inline-flex;
    align-items: center;
    gap: 7px;
    font-size: 11px;
    font-weight: 700;
    color: #a7f3d0;
    background: rgba(16, 185, 129, 0.14);
    border: 1px solid rgba(52, 211, 153, 0.45);
    padding: 5px 11px;
    border-radius: 999px;
    cursor: pointer;
    white-space: nowrap;
  }
  .dev-pill.pending {
    color: #fde68a;
    background: rgba(245, 158, 11, 0.18);
    border-color: rgba(251, 191, 36, 0.65);
  }
  .dev-dot {
    width: 8px;
    height: 8px;
    border-radius: 999px;
    background: #34d399;
    box-shadow: 0 0 8px #34d399;
  }
  .dev-pill.pending .dev-dot {
    background: #fbbf24;
    box-shadow: 0 0 8px #fbbf24;
  }
  .dev-drawer {
    display: none;
    background: linear-gradient(180deg, rgba(14, 22, 40, 0.98) 0%, rgba(10, 17, 32, 0.98) 100%);
    border-bottom: 1px solid var(--border);
    padding: 12px 18px;
  }
  .dev-drawer.open { display: block; }
  .dev-top {
    display: flex;
    flex-wrap: wrap;
    justify-content: space-between;
    align-items: center;
    gap: 10px;
    margin-bottom: 10px;
  }
  .dev-chips { display: flex; flex-wrap: wrap; gap: 6px; align-items: center; }
  .dev-chip {
    font-size: 11px;
    padding: 3px 8px;
    border-radius: 6px;
    border: 1px solid var(--border);
    background: var(--card);
    color: var(--muted);
  }
  .dev-chip strong { color: var(--fg); }
  .dev-grid {
    display: grid;
    grid-template-columns: 1.35fr 1fr;
    gap: 12px;
  }
  @media (max-width: 980px) { .dev-grid { grid-template-columns: 1fr; } }
  .dev-box {
    background: #060b16;
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 8px 10px;
    max-height: 185px;
    overflow: auto;
  }
  .dev-box-title {
    font-size: 11px;
    font-weight: 700;
    color: var(--acc2);
    margin-bottom: 6px;
    text-transform: uppercase;
    letter-spacing: 0.4px;
  }
  .dev-feed-row {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
    font-size: 11px;
    padding: 3px 6px;
    border-radius: 5px;
    color: var(--muted);
  }
  .dev-feed-row.fresh {
    background: rgba(34, 211, 238, 0.12);
    color: var(--fg);
  }
  .dev-feed-row code {
    font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
    color: inherit;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  .hot-toast {
    position: fixed;
    right: 18px;
    bottom: 18px;
    z-index: 90;
    background: rgba(6, 78, 59, 0.96);
    border: 1px solid #34d399;
    color: #ecfdf5;
    padding: 10px 14px;
    border-radius: 10px;
    font-size: 12px;
    font-weight: 700;
    box-shadow: 0 10px 30px rgba(0, 0, 0, 0.45);
    display: none;
  }
  .hot-toast.show { display: block; }
</style>
</head>
<body>
<header>
  <div class="brand">
    <span class="logo">OPENPPT</span>
    <div>
      <div><strong>OpenPPT Studio</strong> <span class="sub">Dual-Flagship Native PPTX Workbench</span></div>
    </div>
  </div>
  <nav class="tabs" aria-label="Studio Tracks">
    <button class="tab" data-track="trackA" onclick="switchTrack('trackA')">自动智能组卷 (Auto Mode)</button>
    <button class="tab active" data-track="trackB" onclick="switchTrack('trackB')">全可控选配工作台 (Full-Control Studio)</button>
    <button class="tab" data-track="trackC" onclick="switchTrack('trackC')">OpenPPT-IR Brief 直接编译</button>
  </nav>
  <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
    <button id="devMonitorBtn" class="dev-pill" onclick="toggleDevDrawer()" title="展开/收起实时开发热载监控">
      <span class="dev-dot"></span>
      <span id="devMonitorTxt">LIVE 热载监控 | Gen #1</span>
    </button>
    <div id="stats" class="stats-pill">Loading library...</div>
  </div>
</header>
<section id="devDrawer" class="dev-drawer open" aria-label="Live Hot-Reload Monitor">
  <div class="dev-top">
    <div id="devChips" class="dev-chips">
      <span class="dev-chip"><strong>热载引擎</strong> 连接中...</span>
    </div>
    <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;">
      <label class="check-line"><input id="devAutoReloadCheck" type="checkbox" checked /> 自动热刷新界面 (保留表单状态)</label>
      <button class="btn xs sec" onclick="manualHotRefresh()">立即刷新</button>
      <button class="btn xs sec" onclick="toggleDevDrawer(false)">收起面板</button>
    </div>
  </div>
  <div class="dev-grid">
    <div class="dev-box">
      <div class="dev-box-title">实时源码变更流 (Carbon 内核与 Codex 协同开发动态)</div>
      <div id="devRecentFiles"><div class="dev-feed-row">正在读取开发文件状态...</div></div>
    </div>
    <div class="dev-box">
      <div class="dev-box-title">热重载事件日志 (/api/dev/status)</div>
      <div id="devReloadEvents"><div class="dev-feed-row">等待初次同步...</div></div>
    </div>
  </div>
</section>
<div id="hotReloadToast" class="hot-toast"></div>

<!-- Track A: Auto Mode -->
<section id="trackA" class="track-view">
  <div class="auto-grid">
    <div class="pane">
      <h3 class="pane-title"><span>Track A: 自动智能组卷 (Auto Mode)</span><span class="pill auto">One-Click Draft &amp; Compose</span></h3>
      <div>
        <label for="autoTopic">汇报主题 (Topic)</label>
        <input id="autoTopic" type="text" value="新一代多模态边缘智能诊断平台" />
      </div>
      <div class="grid2">
        <div>
          <label for="autoMode">模式 (Mode)</label>
          <select id="autoMode">
            <option value="flagship_3d">flagship_3d (炫酷 3D 旗舰)</option>
            <option value="scientific">scientific (学术汇报科研)</option>
          </select>
        </div>
        <div>
          <label for="autoStyle">配色风格 (Style)</label>
          <select id="autoStyle">
            <option value="auto">auto (智能匹配风格)</option>
          </select>
        </div>
      </div>
      <div>
        <label for="autoChapters">章节目录 (逗号或换行分隔)</label>
        <textarea id="autoChapters" rows="3">背景痛点, 核心架构, 实验对比, 落地路线</textarea>
      </div>
      <div>
        <label for="autoScenes">自定义场景序列 (可选, 逗号分隔)</label>
        <input id="autoScenes" type="text" placeholder="留空自动规划, 如: cover,toc,pain_points,tech_architecture,market_charts,closing" />
      </div>
      <div class="row">
        <button class="btn" onclick="autoDraftIntoWorkbench()">生成可控草案并进入工作台</button>
        <button class="btn ok" onclick="autoComposeDownload()">一键组装并下载 .pptx</button>
      </div>
      <div class="row">
        <button class="btn sec" onclick="autoPreviewContract()">生成并预览 contract.json</button>
      </div>
      <div id="autoStatus" class="status-line">Ready.</div>
    </div>
    <div class="pane">
      <h3 class="pane-title"><span>自动组卷输出预览 (Recipe &amp; Contract)</span></h3>
      <pre id="autoOutput" class="out-box" style="max-height:420px;">点击左侧按钮生成草案或导出 PPTX。</pre>
    </div>
  </div>
</section>

<!-- Track B: Full-Control 3-Pane Studio -->
<section id="trackB" class="track-view active">
  <div class="workbench-grid">
    <!-- Left Pane: Direct Upload + Catalog Gallery + Local BYOT -->
    <aside class="pane">
      <h3 class="pane-title">
        <span>上传自有模板与母版画廊</span>
        <div class="row" style="flex:0 0 auto;gap:4px;">
          <button id="viewSlidesBtn" class="btn xs" onclick="setGalleryView('slides')">单页</button>
          <button id="viewDecksBtn" class="btn xs sec" onclick="setGalleryView('decks')">整套</button>
        </div>
      </h3>

      <div class="section-box">
        <div class="section-label">上传自有 .pptx 模板 (/api/vault/upload)</div>
        <div id="uploadDropzone" class="dropzone" onclick="document.getElementById('uploadFileInput').click()">
          <div class="dropzone-title">上传自有 .pptx 模板</div>
          <div class="dropzone-sub">拖拽 .pptx 到此处或点击选择本地文件 (支持高达 65MB)</div>
          <input id="uploadFileInput" type="file" accept=".pptx" style="display:none;" onchange="handleUploadFileSelect(this.files)" />
        </div>
        <div class="grid2" style="margin-top:7px;">
          <input id="uploadName" type="text" placeholder="模板显示名称 (可选)" />
          <select id="uploadMode">
            <option value="">自动识别模式 (auto)</option>
            <option value="flagship_3d">flagship_3d</option>
            <option value="scientific">scientific</option>
          </select>
        </div>
        <label class="check-line" style="margin-top:7px;">
          <input id="keepBrandingCheck" type="checkbox" checked /> 保留自有校徽与企业 Logo (keep_branding)
        </label>
        <div id="uploadStatus" class="status-line" style="margin-top:5px;"></div>
        <div id="uploadedDeckCard" class="upload-result">
          <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
            <strong id="uploadedDeckTitle" style="font-size:12px;">已上传模板</strong>
            <span id="uploadedDeckMeta" class="pill ok">0 页</span>
          </div>
          <div id="uploadedThemeSwatches" class="swatches"></div>
          <div style="display:flex;flex-direction:column;gap:5px;">
            <button class="btn sm ok" onclick="loadUploadedDeck1to1()">整套 1:1 原位载入编辑</button>
            <div class="grid2">
              <button class="btn xs sec" onclick="storeUploadedForMix()">仅入库供跨套混搭</button>
              <button class="btn xs" onclick="applyUploadedThemeColors()">应用上传模板主题色</button>
            </div>
          </div>
        </div>
      </div>

      <div class="section-box">
        <div class="section-label">筛选与检索 (/api/catalog/slides)</div>
        <div class="grid2">
          <div>
            <label for="galMode">Mode</label>
            <select id="galMode" onchange="loadGallery()">
              <option value="all">全部 Mode</option>
              <option value="flagship_3d">flagship_3d</option>
              <option value="scientific">scientific</option>
              <option value="custom">自有上传模板 (custom)</option>
            </select>
          </div>
          <div>
            <label for="galScene">Scene 场景</label>
            <select id="galScene" onchange="loadGallery()">
              <option value="all">全部场景</option>
            </select>
          </div>
          <div>
            <label for="galColor">Color Family 色系</label>
            <select id="galColor" onchange="loadGallery()">
              <option value="all">全部色系</option>
            </select>
          </div>
          <div>
            <label for="galDeckId">Deck ID (可选)</label>
            <input id="galDeckId" type="text" placeholder="全部母版" />
          </div>
        </div>
        <div class="row" style="margin-top:7px;">
          <label class="check-line"><input id="galHasChart" type="checkbox" onchange="loadGallery()" /> 含图表</label>
          <label class="check-line"><input id="galHasTable" type="checkbox" onchange="loadGallery()" /> 含表格</label>
        </div>
        <div class="row" style="margin-top:7px;">
          <input id="galQuery" type="text" placeholder="关键词检索母版/标题/场景..." onkeydown="if(event.key==='Enter')loadGallery()" />
          <button class="btn sm" style="flex:0 0 auto;" onclick="loadGallery()">检索</button>
        </div>
      </div>

      <div class="section-box">
        <div class="section-label">本地路径注册 BYOT (/api/vault/register)</div>
        <div style="display:flex;flex-direction:column;gap:6px;">
          <input id="byotPath" type="text" placeholder="本机 .pptx 绝对路径, 如 D:\templates\brand.pptx" />
          <div class="row">
            <input id="byotName" type="text" placeholder="母版名称 (可选)" />
            <select id="byotMode" style="flex:0 0 115px;">
              <option value="flagship_3d">flagship_3d</option>
              <option value="scientific">scientific</option>
            </select>
            <button class="btn sm sec" style="flex:0 0 auto;" onclick="registerByotTemplate()">注册路径</button>
          </div>
          <div id="byotStatus" class="status-line"></div>
        </div>
      </div>

      <div id="galleryStatus" class="status-line">加载画廊中...</div>
      <div id="galleryContainer" class="gallery-list"></div>
    </aside>

    <!-- Center Pane: Ordered Outline + Component Previewer -->
    <main class="pane">
      <h3 class="pane-title">
        <span>逐页大纲与组件槽位面板</span>
        <span id="anchorBadge" class="pill">Anchor: Auto</span>
      </h3>

      <div class="section-box">
        <div class="row">
          <div style="flex:2;">
            <label for="wbTopic">当前配方主题 (Topic)</label>
            <input id="wbTopic" type="text" value="新一代智能边缘计算与全光互联平台" oninput="syncRecipeMeta()" />
          </div>
          <div>
            <label for="wbMode">Mode</label>
            <select id="wbMode" onchange="syncRecipeMeta()">
              <option value="flagship_3d">flagship_3d</option>
              <option value="scientific">scientific</option>
            </select>
          </div>
          <div style="flex:0 0 auto;align-self:end;">
            <button class="btn sm" onclick="draftIntoCenter()">自动生成大纲</button>
          </div>
        </div>
      </div>

      <div class="section-box">
        <div class="section-label">逐页结构编排 (Pinned 锁定 vs Auto 自动 | 备选推荐 Top-N)</div>
        <div id="outlineList" class="outline-list"></div>
      </div>

      <section class="section-box" id="slideSlotEditor" aria-labelledby="slotTitle">
        <div class="slot-heading">
          <h4 id="slotTitle">本页文字</h4>
          <button type="button" id="loadSlots" class="btn sm sec" onclick="previewRecipeContract()" hidden>读取文字槽位</button>
        </div>
        <div class="slot-status" id="slotStatus" role="status"></div>
        <div id="slotFields"></div>
      </section>

      <div class="section-box">
        <div class="section-label">选中页 9 种 3D 图表配置与增强开关</div>
        <div id="slideChartEditor">
          <div class="grid2">
            <div>
              <label for="chartTypeSelect">3D 图表类型 (9 种原生 3D)</label>
              <select id="chartTypeSelect" onchange="applyChartOverrideToSelected()"></select>
            </div>
            <div>
              <label for="chartPeakCallout">峰值标注 (peak_callout)</label>
              <input id="chartPeakCallout" type="text" placeholder="可选，例如 峰值 680 TOPS" onchange="applyChartOverrideToSelected()" />
            </div>
          </div>
          <div class="row" style="margin-top:8px;">
            <label class="check-line"><input id="chartTrendArrow" type="checkbox" checked onchange="applyChartOverrideToSelected()" /> trend_arrow 趋势箭</label>
            <label class="check-line"><input id="chartPedestal" type="checkbox" checked onchange="applyChartOverrideToSelected()" /> pedestal 3D 底座</label>
            <button class="btn xs sec" style="flex:0 0 auto;" onclick="clearChartOverride()">清除图表覆盖</button>
          </div>
        </div>
      </div>

      <div class="section-box">
        <div class="section-label">4 种声明式视觉卡实时预览器 (/api/component/preview)</div>
        <div class="row" style="flex-wrap:wrap;margin-bottom:8px;">
          <button class="btn xs comp-tab" data-comp="ui_dashboard" onclick="selectVisualCard('ui_dashboard')">ui_dashboard</button>
          <button class="btn xs sec comp-tab" data-comp="arch_blueprint" onclick="selectVisualCard('arch_blueprint')">arch_blueprint</button>
          <button class="btn xs sec comp-tab" data-comp="workflow_loop" onclick="selectVisualCard('workflow_loop')">workflow_loop</button>
          <button class="btn xs sec comp-tab" data-comp="metric_spotlight" onclick="selectVisualCard('metric_spotlight')">metric_spotlight</button>
        </div>
        <div class="grid2">
          <div>
            <label for="compPropsBox">组件 Props JSON</label>
            <textarea id="compPropsBox" class="mono" rows="8"></textarea>
            <div class="row" style="margin-top:7px;">
              <button class="btn sm" onclick="previewVisualCard()">实时渲染预览 PNG</button>
              <button class="btn sm ok" onclick="bindVisualCardToSlide()">绑定到选中页</button>
            </div>
          </div>
          <div>
            <label>2x 超采样 PNG 预览</label>
            <div class="comp-preview-box">
              <img id="componentPreviewImg" alt="Visual card preview" style="display:none;" />
              <span id="componentPreviewHint" style="font-size:11px;color:var(--muted);padding:12px;text-align:center;">点击 "实时渲染预览 PNG" 调用 /api/component/preview</span>
            </div>
          </div>
        </div>
      </div>
    </main>

    <!-- Right Pane: 17 Palettes / Custom Colors / 24 Fonts / Recipe Export -->
    <aside class="pane">
      <h3 class="pane-title"><span>配色 | 自定义取色 | 24 字体 | 导出</span></h3>

      <div class="section-box">
        <div class="section-label">17 套双旗舰精选色板</div>
        <div id="wbPalettes" class="pal-grid"></div>
      </div>

      <div class="section-box">
        <div class="section-label">自定义 HEX 取色覆盖</div>
        <label class="check-line" style="margin-bottom:7px;">
          <input id="useCustomColors" type="checkbox" onchange="syncStyleConfig()" /> 启用自定义主色/强调色/舞台底色
        </label>
        <div style="display:flex;flex-direction:column;gap:6px;">
          <div class="color-pick-row">
            <label style="width:62px;margin:0;">primary</label>
            <input id="pickPrimary" type="color" value="#0B4F8A" oninput="syncHexFromPicker('Primary')" />
            <input id="hexPrimary" type="text" value="#0B4F8A" onchange="syncPickerFromHex('Primary')" />
          </div>
          <div class="color-pick-row">
            <label style="width:62px;margin:0;">accent</label>
            <input id="pickAccent" type="color" value="#00D4FF" oninput="syncHexFromPicker('Accent')" />
            <input id="hexAccent" type="text" value="#00D4FF" onchange="syncPickerFromHex('Accent')" />
          </div>
          <div class="color-pick-row">
            <label style="width:62px;margin:0;">stage_bg</label>
            <input id="pickStageBg" type="color" value="#061229" oninput="syncHexFromPicker('StageBg')" />
            <input id="hexStageBg" type="text" value="#061229" onchange="syncPickerFromHex('StageBg')" />
          </div>
        </div>
      </div>

      <div class="section-box">
        <div class="section-label">24 款免费商用字体选配 (/api/catalog/fonts)</div>
        <div class="grid2">
          <div>
            <label for="fontDisplay">主视觉标题 (display_ea)</label>
            <select id="fontDisplay" onchange="syncFontConfig()"></select>
          </div>
          <div>
            <label for="fontHeading">页标题 (heading_ea)</label>
            <select id="fontHeading" onchange="syncFontConfig()"></select>
          </div>
          <div>
            <label for="fontBody">正文字体 (body_ea)</label>
            <select id="fontBody" onchange="syncFontConfig()"></select>
          </div>
          <div>
            <label for="fontLatin">数字英文 (body_latin)</label>
            <select id="fontLatin" onchange="syncFontConfig()"></select>
          </div>
        </div>
      </div>

      <div class="section-box">
        <div class="section-label">章节标签与外壳统一</div>
        <label for="wbChapters">章节列表 (Chapters, 逗号分隔)</label>
        <input id="wbChapters" type="text" value="背景痛点, 核心架构, 实验对比, 落地路线" onchange="syncRecipeMeta()" />
        <label class="check-line" style="margin-top:8px;">
          <input id="wbHarmonizeShell" type="checkbox" checked onchange="syncRecipeMeta()" /> harmonize_shell (统一顶栏导航与页码外壳)
        </label>
      </div>

      <div class="section-box">
        <div class="section-label">配方导出与构建 (/api/recipe/compose)</div>
        <div class="grid2">
          <button class="btn sec" onclick="exportRecipeJson()">导出 recipe.json</button>
          <button class="btn" onclick="previewRecipeContract()">预览 contract.json</button>
          <button class="btn ok" onclick="composeAndDownloadPptx()">组装并下载 .pptx</button>
          <button class="btn warn" style="grid-column:1/-1" onclick="rewriteExportPptx()">应用组件与槽位并导出 PPTX</button>
        </div>
        <div id="wbStatus" class="status-line" style="margin-top:7px;">Ready.</div>
      </div>

      <pre id="workbenchOutput" class="out-box">配方与契约输出将显示在此处。</pre>
    </aside>
  </div>
</section>

<!-- Track C: Legacy OpenPPT-IR Brief -->
<section id="trackC" class="track-view">
  <div class="auto-grid">
    <section class="pane">
      <h3 class="pane-title"><span>OpenPPT-IR Brief (JSON)</span><span class="pill">Direct Vector Compiler</span></h3>
      <textarea id="briefBox" class="mono" style="height:430px;"></textarea>
      <div class="row">
        <button class="btn" onclick="buildAndDownload()">Build &amp; Download .pptx</button>
        <button class="btn sec" onclick="auditOnly()">Validate / Audit</button>
      </div>
    </section>
    <section class="pane">
      <h3 class="pane-title"><span>Curated Dual-Flagship Palettes</span></h3>
      <div id="palettes" class="pal-grid" style="max-height:290px;"></div>
      <h3 class="pane-title" style="margin-top:6px;"><span>Build Report</span></h3>
      <pre id="reportBox" class="out-box">Ready.</pre>
    </section>
  </div>
</section>

<script>
const DEFAULT_SAMPLE_BRIEF = {
  topic: "OpenPPT 双旗舰演示引擎",
  subtitle: "语料蒸馏原生矢量工艺与自动约束排版",
  presenter: "OpenPPT Team",
  mode: "scientific",
  palette: "nsfc_navy",
  chapters: ["背景痛点", "架构路线", "实证对比"],
  slides: [
    { archetype: "cover", title: "OpenPPT 开源引擎", subtitle: "原生可编辑 PPTX 自动生成架构" },
    { archetype: "bento_cards", chapter_index: 0, title: "核心设计原则", units: [
      { badge: "01", title: "高密度矢量工艺", body: "基于双库语料蒸馏 **30+** 原语组件" },
      { badge: "02", title: "零重叠确定排版", body: "真实字形测量与自动分页" }
    ]}
  ]
};

const CHART_LABELS = {
  cylinder_3d: "3D 圆柱柱状图 (cylinder_3d)",
  column_3d: "3D 棱柱柱状图 (column_3d)",
  bar_3d: "3D 横向条形图 (bar_3d)",
  stacked_column_3d: "3D 堆叠柱状图 (stacked_column_3d)",
  percent_stacked_column_3d: "3D 百分比堆叠柱状图 (percent_stacked_column_3d)",
  cone_3d: "3D 圆锥柱状图 (cone_3d)",
  pyramid_3d: "3D 金字塔柱状图 (pyramid_3d)",
  pie_3d: "3D 立体饼图 (pie_3d)",
  area_3d: "3D 立体面积图 (area_3d)"
};

const state = {
  info: null,
  palettes: {},
  fonts: [],
  visualCards: {},
  activeCompId: "ui_dashboard",
  compPropsById: {},
  galleryView: "slides",
  gallerySlides: [],
  galleryDecks: [],
  selectedSlideIdx: 0,
  alternativesByIdx: {},
  lastUploaded: null,
  lastContract: null,
  recipe: {
    topic: "新一代智能边缘计算与全光互联平台",
    mode: "flagship_3d",
    style: "neon_blue",
    anchor_ref: null,
    chapters: ["背景痛点", "核心架构", "实验对比", "落地路线"],
    harmonize_shell: true,
    keep_branding: true,
    custom_palette: null,
    font_profile: {
      display_ea: "优设标题黑",
      heading_ea: "HarmonyOS Sans SC Bold",
      body_ea: "HarmonyOS Sans SC",
      body_latin: "Roboto"
    },
    slides: []
  }
};

function esc(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function getSlideRef(item) {
  if (!item) return "";
  if (item.slide_ref) return String(item.slide_ref);
  if (item.ref) return String(item.ref);
  if (item.deck_id && (item.page || item.p || item.orig_p)) {
    const pno = String(item.page || item.p || item.orig_p).padStart(2, "0");
    return `${item.deck_id}#p${pno}`;
  }
  return "";
}

function getSlidesArray() {
  if (Array.isArray(state.recipe.slides)) return state.recipe.slides;
  if (Array.isArray(state.recipe.sequence)) return state.recipe.sequence;
  state.recipe.slides = [];
  return state.recipe.slides;
}

function switchTrack(trackId) {
  document.querySelectorAll(".tab").forEach(el => el.classList.toggle("active", el.dataset.track === trackId));
  document.querySelectorAll(".track-view").forEach(el => el.classList.toggle("active", el.id === trackId));
}

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

function setupUploadDropzone() {
  const dz = document.getElementById("uploadDropzone");
  if (!dz) return;
  dz.addEventListener("dragover", e => {
    e.preventDefault();
    dz.classList.add("dragover");
  });
  dz.addEventListener("dragleave", () => dz.classList.remove("dragover"));
  dz.addEventListener("drop", e => {
    e.preventDefault();
    dz.classList.remove("dragover");
    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
      handleUploadFileSelect(e.dataTransfer.files);
    }
  });
}

async function handleUploadFileSelect(fileList) {
  const file = fileList && fileList[0];
  if (!file) return;
  const statusEl = document.getElementById("uploadStatus");
  const nameVal = document.getElementById("uploadName").value.trim();
  const modeVal = document.getElementById("uploadMode").value;
  const keepBranding = document.getElementById("keepBrandingCheck").checked;

  statusEl.textContent = `正在上传并解析 ${file.name}...`;
  try {
    const buf = await file.arrayBuffer();
    const headers = {
      "Content-Type": "application/octet-stream",
      "X-Filename": encodeURIComponent(file.name),
      "X-Keep-Branding": keepBranding ? "true" : "false"
    };
    if (nameVal) headers["X-Template-Name"] = encodeURIComponent(nameVal);
    if (modeVal) headers["X-Mode"] = modeVal;

    const resp = await fetch("/api/vault/upload", {
      method: "POST",
      headers,
      body: buf
    });
    const data = await resp.json();
    if (!resp.ok) {
      statusEl.textContent = "上传失败: " + (data.error || resp.status);
      return;
    }
    state.lastUploaded = data;
    renderUploadedDeckCard(data);
    statusEl.textContent = `模板 ${data.deck?.name || file.name} 解析成功!`;
  } catch (err) {
    statusEl.textContent = "上传出错: " + err.message;
  }
}

function extractHexTokens(themeColors) {
  const tokens = [];
  if (!themeColors) return tokens;
  if (Array.isArray(themeColors)) {
    for (const c of themeColors) {
      const clean = String(c || "").replace(/^#/, "").trim();
      if (/^[0-9A-Fa-f]{6}$/.test(clean)) tokens.push(["color", clean.toUpperCase()]);
    }
    return tokens;
  }
  for (const [k, v] of Object.entries(themeColors)) {
    const clean = String(v || "").replace(/^#/, "").trim();
    if (/^[0-9A-Fa-f]{6}$/.test(clean)) tokens.push([k, clean.toUpperCase()]);
  }
  return tokens;
}

function renderUploadedDeckCard(data) {
  const card = document.getElementById("uploadedDeckCard");
  const deck = data.deck || {};
  const nSlides = deck.n_slides || deck.slide_count || (data.contract && data.contract.slide_count) || ((data.recipe_1to1 && data.recipe_1to1.slides) ? data.recipe_1to1.slides.length : 0);
  document.getElementById("uploadedDeckTitle").textContent = deck.name || deck.deck_id || "自有模板";
  document.getElementById("uploadedDeckMeta").textContent = `${nSlides} 页 | ${deck.deck_id || ""}`;

  const swBox = document.getElementById("uploadedThemeSwatches");
  const hexTokens = extractHexTokens(data.theme_colors);
  swBox.innerHTML = hexTokens.slice(0, 8).map(([k, h]) =>
    `<span class="theme-chip"><span class="sw" style="background:#${esc(h)};width:12px;height:12px;"></span>${esc(k)} #${esc(h)}</span>`
  ).join("");
  card.classList.add("visible");
}

function loadUploadedDeck1to1() {
  if (!state.lastUploaded || !state.lastUploaded.recipe_1to1) {
    document.getElementById("uploadStatus").textContent = "请先上传一个 .pptx 模板";
    return;
  }
  loadRecipeIntoState(state.lastUploaded.recipe_1to1, state.lastUploaded.contract);
  document.getElementById("slideSlotEditor").scrollIntoView({ block: "nearest" });
  document.getElementById("workbenchOutput").textContent = JSON.stringify(state.lastUploaded, null, 2);
  document.getElementById("wbStatus").textContent = `已按 1:1 原位结构载入 ${state.lastUploaded.deck?.name || "上传模板"}`;
}

async function storeUploadedForMix() {
  if (!state.lastUploaded || !state.lastUploaded.deck) return;
  document.getElementById("galMode").value = "custom";
  document.getElementById("galDeckId").value = state.lastUploaded.deck.deck_id || "";
  setGalleryView("slides");
  document.getElementById("uploadStatus").textContent = "已入库并筛选至自有上传模板";
}

function applyUploadedThemeColors() {
  if (!state.lastUploaded) return;
  const tc = state.lastUploaded.theme_colors || {};
  const tokens = extractHexTokens(tc);
  const byKey = {};
  for (const [k, h] of tokens) byKey[k.toLowerCase()] = h;
  const fallbackHexes = tokens.map(t => t[1]);

  const pri = byKey.primary || byKey.accent1 || byKey.dk2 || fallbackHexes[0] || "0B4F8A";
  const acc = byKey.accent || byKey.accent2 || byKey.accent1 || fallbackHexes[1] || pri;
  const bg = byKey.stage_bg || byKey.lt1 || byKey.bg1 || byKey.dk1 || fallbackHexes[2] || "061229";

  document.getElementById("useCustomColors").checked = true;
  document.getElementById("pickPrimary").value = "#" + pri;
  document.getElementById("hexPrimary").value = "#" + pri;
  document.getElementById("pickAccent").value = "#" + acc;
  document.getElementById("hexAccent").value = "#" + acc;
  document.getElementById("pickStageBg").value = "#" + bg;
  document.getElementById("hexStageBg").value = "#" + bg;
  syncStyleConfig();
  document.getElementById("wbStatus").textContent = `已套用上传模板主题色 (#${pri} / #${acc})`;
}

async function initStudio() {
  setupUploadDropzone();
  document.getElementById("briefBox").value = JSON.stringify(DEFAULT_SAMPLE_BRIEF, null, 2);
  try {
    const infoResp = await fetch("/api/info");
    const info = await infoResp.json();
    state.info = info;
    state.palettes = info.palettes || {};

    const nPal = Object.keys(state.palettes).length;
    document.getElementById("stats").textContent =
      `Palettes: ${nPal} | Motifs: ${info.motifs_count} | Fonts: ${info.fonts_count || 24} | Components: ${info.components_count || 0}`;

    populatePalettes();
    populateScenes(info.scenes || []);
    populateChartTypes(info.chart_types || Object.keys(CHART_LABELS));
  } catch (err) {
    document.getElementById("stats").textContent = "Info load failed";
  }

  await Promise.all([loadFonts(), loadVisualCards()]);
  restoreHotStateIfPresent();
  renderOutline();
  await loadGallery();
  initDevMonitor();
}

const devMonitorState = {
  initialUiSig: null,
  drawerOpen: true,
  reloading: false
};

function toggleDevDrawer(forceOpen) {
  const drawer = document.getElementById("devDrawer");
  if (!drawer) return;
  const next = typeof forceOpen === "boolean" ? forceOpen : !drawer.classList.contains("open");
  drawer.classList.toggle("open", next);
  devMonitorState.drawerOpen = next;
  try { sessionStorage.setItem("openppt_dev_drawer_open", next ? "1" : "0"); } catch (_) {}
}

function saveHotStateToSession() {
  try {
    const activeTab = document.querySelector(".tab.active");
    const payload = {
      activeTrack: activeTab ? activeTab.dataset.track : "trackB",
      autoTopic: document.getElementById("autoTopic")?.value || "",
      autoMode: document.getElementById("autoMode")?.value || "flagship_3d",
      autoStyle: document.getElementById("autoStyle")?.value || "auto",
      autoChapters: document.getElementById("autoChapters")?.value || "",
      autoScenes: document.getElementById("autoScenes")?.value || "",
      wbTopic: document.getElementById("wbTopic")?.value || "",
      wbMode: document.getElementById("wbMode")?.value || "flagship_3d",
      wbChapters: document.getElementById("wbChapters")?.value || "",
      recipe: state.recipe,
      selectedSlideIdx: state.selectedSlideIdx,
      lastUploaded: state.lastUploaded,
      lastContract: state.lastContract === state.lastUploaded?.contract ? "uploaded" : state.lastContract,
      devAutoReload: document.getElementById("devAutoReloadCheck")?.checked !== false,
      drawerOpen: document.getElementById("devDrawer")?.classList.contains("open") !== false
    };
    sessionStorage.setItem("openppt_hot_state_v1", JSON.stringify(payload));
  } catch (_) {}
}

function restoreHotStateIfPresent() {
  try {
    const drawerPref = sessionStorage.getItem("openppt_dev_drawer_open");
    if (drawerPref === "0") toggleDevDrawer(false);
    const raw = sessionStorage.getItem("openppt_hot_state_v1");
    if (!raw) return;
    sessionStorage.removeItem("openppt_hot_state_v1");
    const saved = JSON.parse(raw);
    if (saved.activeTrack) switchTrack(saved.activeTrack);
    if (saved.autoTopic) document.getElementById("autoTopic").value = saved.autoTopic;
    if (saved.autoMode) document.getElementById("autoMode").value = saved.autoMode;
    if (saved.autoStyle) document.getElementById("autoStyle").value = saved.autoStyle;
    if (saved.autoChapters) document.getElementById("autoChapters").value = saved.autoChapters;
    if (saved.autoScenes) document.getElementById("autoScenes").value = saved.autoScenes;
    if (typeof saved.devAutoReload === "boolean") {
      document.getElementById("devAutoReloadCheck").checked = saved.devAutoReload;
    }
    if (typeof saved.drawerOpen === "boolean") toggleDevDrawer(saved.drawerOpen);
    if (saved.lastUploaded) {
      state.lastUploaded = saved.lastUploaded;
      renderUploadedDeckCard(saved.lastUploaded);
    }
    const contract = saved.lastContract === "uploaded" ? saved.lastUploaded?.contract : saved.lastContract;
    if (saved.recipe) loadRecipeIntoState(saved.recipe, contract);
    if (typeof saved.selectedSlideIdx === "number") state.selectedSlideIdx = saved.selectedSlideIdx;
    const toast = document.getElementById("hotReloadToast");
    if (toast) {
      toast.textContent = "Studio 界面已热更新并恢复当前工作区状态";
      toast.classList.add("show");
      setTimeout(() => toast.classList.remove("show"), 2600);
    }
  } catch (_) {}
}

function manualHotRefresh() {
  saveHotStateToSession();
  window.location.reload();
}

function formatAgeSec(sec) {
  const s = Number(sec || 0);
  if (s < 5) return "刚刚";
  if (s < 60) return `${s}s 前`;
  const m = Math.floor(s / 60);
  return `${m}m 前`;
}

async function devPollTick() {
  if (devMonitorState.reloading) return;
  try {
    const resp = await fetch("/api/dev/status", { cache: "no-store" });
    if (!resp.ok) return;
    const data = await resp.json();
    if (!devMonitorState.initialUiSig && data.ui_signature) {
      devMonitorState.initialUiSig = data.ui_signature;
    }
    const isPending = data.compile_state === "syntax_pending";
    const btn = document.getElementById("devMonitorBtn");
    const txt = document.getElementById("devMonitorTxt");
    if (btn) btn.classList.toggle("pending", isPending);
    const codexObj = data.codex_session || null;
    const codexBadge = codexObj
      ? (codexObj.active_turn_running ? "Codex 开发中" : `Codex Turn ${codexObj.turns_completed || 0}`)
      : "热载就绪";
    if (txt) {
      txt.textContent = isPending
        ? `写入校验中 | Gen #${data.reload_generation}`
        : `LIVE 热载 | Gen #${data.reload_generation} | ${codexBadge}`;
    }

    const chipsEl = document.getElementById("devChips");
    if (chipsEl) {
      const chips = [
        `<span class="dev-chip"><strong>热载</strong> ${data.hot_reload ? "AST 保护开启" : "已关闭"}</span>`,
        `<span class="dev-chip"><strong>重载代数</strong> Gen #${esc(data.reload_generation)}</span>`,
        `<span class="dev-chip"><strong>UI 指纹</strong> ${esc(data.ui_signature || "-")}</span>`,
        `<span class="dev-chip"><strong>服务端时钟</strong> ${esc(data.server_time || "-")}</span>`
      ];
      if (codexObj && codexObj.session_id) {
        chips.push(`<span class="dev-chip"><strong>Codex</strong> ${esc(codexObj.session_id.slice(0, 8))} | ${esc(codexBadge)}</span>`);
      }
      if (isPending && data.compile_detail) {
        chips.push(`<span class="dev-chip" style="border-color:#fbbf24;color:#fde68a;"><strong>暂缓重载</strong> ${esc(data.compile_detail)}</span>`);
      }
      chipsEl.innerHTML = chips.join("");
    }

    const filesEl = document.getElementById("devRecentFiles");
    if (filesEl && Array.isArray(data.recent_files)) {
      filesEl.innerHTML = data.recent_files.map(f => {
        const fresh = Number(f.age_sec || 999) <= 20;
        return `<div class="dev-feed-row ${fresh ? "fresh" : ""}">
          <code>${esc(f.path)}</code>
          <span style="white-space:nowrap;">${esc(f.mtime_hms)} | ${esc(formatAgeSec(f.age_sec))} | ${esc(f.size_kb)} KB</span>
        </div>`;
      }).join("") || `<div class="dev-feed-row">暂无源码变动</div>`;
    }

    const evEl = document.getElementById("devReloadEvents");
    if (evEl && Array.isArray(data.reload_events)) {
      evEl.innerHTML = data.reload_events.map(ev => {
        const fileList = Array.isArray(ev.files) ? ev.files.join(", ") : "";
        return `<div class="dev-feed-row fresh">
          <code>Gen #${esc(ev.generation)} | ${esc(fileList)}</code>
          <span style="white-space:nowrap;">${esc(ev.time || "")}</span>
        </div>`;
      }).join("") || `<div class="dev-feed-row">尚无模块热重载事件</div>`;
    }

    const autoCheck = document.getElementById("devAutoReloadCheck");
    if (
      autoCheck &&
      autoCheck.checked &&
      !isPending &&
      devMonitorState.initialUiSig &&
      data.ui_signature &&
      data.ui_signature !== devMonitorState.initialUiSig
    ) {
      devMonitorState.reloading = true;
      saveHotStateToSession();
      const toast = document.getElementById("hotReloadToast");
      if (toast) {
        toast.textContent = `检测到 Studio 前端更新 (Gen #${data.reload_generation})，正在无缝热刷新...`;
        toast.classList.add("show");
      }
      setTimeout(() => window.location.reload(), 280);
    }
  } catch (_) {}
}

function initDevMonitor() {
  devPollTick();
  setInterval(devPollTick, 1500);
}

function populatePalettes() {
  const legacyGrid = document.getElementById("palettes");
  const wbGrid = document.getElementById("wbPalettes");
  const autoStyleSel = document.getElementById("autoStyle");
  const galColorSel = document.getElementById("galColor");

  legacyGrid.innerHTML = "";
  wbGrid.innerHTML = "";

  const seenColors = new Set();
  for (const [k, p] of Object.entries(state.palettes)) {
    const swatchesHtml = [p.stage_bg, p.primary, p.accent, p.highlight]
      .map(c => `<span class="sw" style="background:#${esc(c)}"></span>`)
      .join("");

    const legEl = document.createElement("div");
    legEl.className = "pal-item";
    legEl.innerHTML = `<div><strong>${esc(k)}</strong> (${esc(p.mode)})</div><div class="swatches">${swatchesHtml}</div>`;
    legEl.onclick = () => {
      try {
        const cur = JSON.parse(document.getElementById("briefBox").value);
        cur.palette = k;
        cur.mode = p.mode;
        document.getElementById("briefBox").value = JSON.stringify(cur, null, 2);
      } catch (_) {}
    };
    legacyGrid.appendChild(legEl);

    const wbEl = document.createElement("div");
    wbEl.className = "pal-item" + (state.recipe.style === k ? " active" : "");
    wbEl.dataset.style = k;
    wbEl.innerHTML = `<div style="display:flex;justify-content:space-between;gap:4px;"><strong>${esc(k)}</strong><span style="color:var(--muted);font-size:10px;">${p.mode === "scientific" ? "sci" : "3D"}</span></div><div class="swatches">${swatchesHtml}</div>`;
    wbEl.onclick = () => selectPalettePreset(k, p);
    wbGrid.appendChild(wbEl);

    const opt = document.createElement("option");
    opt.value = k;
    opt.textContent = `${k} (${p.mode})`;
    autoStyleSel.appendChild(opt);

    if (!seenColors.has(k)) {
      seenColors.add(k);
      const copt = document.createElement("option");
      copt.value = k;
      copt.textContent = k;
      galColorSel.appendChild(copt);
    }
  }
}

function selectPalettePreset(name, pal) {
  state.recipe.style = name;
  if (pal && pal.mode) {
    state.recipe.mode = pal.mode;
    document.getElementById("wbMode").value = pal.mode;
  }
  if (pal) {
    document.getElementById("pickPrimary").value = "#" + pal.primary;
    document.getElementById("hexPrimary").value = "#" + pal.primary;
    document.getElementById("pickAccent").value = "#" + pal.accent;
    document.getElementById("hexAccent").value = "#" + pal.accent;
    document.getElementById("pickStageBg").value = "#" + pal.stage_bg;
    document.getElementById("hexStageBg").value = "#" + pal.stage_bg;
  }
  document.querySelectorAll("#wbPalettes .pal-item").forEach(el => {
    el.classList.toggle("active", el.dataset.style === name);
  });
  syncStyleConfig();
}

function populateScenes(scenes) {
  const sel = document.getElementById("galScene");
  for (const item of scenes) {
    const id = typeof item === "string" ? item : item.id;
    const lbl = typeof item === "string" ? item : (item.label ? `${item.id} (${item.label})` : item.id);
    const opt = document.createElement("option");
    opt.value = id;
    opt.textContent = lbl;
    sel.appendChild(opt);
  }
}

function populateChartTypes(types) {
  const sel = document.getElementById("chartTypeSelect");
  sel.innerHTML = `<option value="">保持原模板 / 自动</option>`;
  for (const ct of types) {
    const opt = document.createElement("option");
    opt.value = ct;
    opt.textContent = CHART_LABELS[ct] || ct;
    sel.appendChild(opt);
  }
}

async function loadFonts() {
  try {
    const resp = await fetch("/api/catalog/fonts");
    const data = await resp.json();
    const list = Array.isArray(data) ? data : (data.fonts || []);
    state.fonts = list;
    const names = list.map(f => typeof f === "string" ? f : (f.name || f.pptx_whitelist_name || f.family || f.file));
    const defaults = {
      fontDisplay: state.recipe.font_profile.display_ea || names[0] || "",
      fontHeading: state.recipe.font_profile.heading_ea || names[6] || names[0] || "",
      fontBody: state.recipe.font_profile.body_ea || names[4] || names[0] || "",
      fontLatin: state.recipe.font_profile.body_latin || "Roboto"
    };
    for (const [id, defVal] of Object.entries(defaults)) {
      const sel = document.getElementById(id);
      sel.innerHTML = "";
      for (const n of names) {
        if (!n) continue;
        const opt = document.createElement("option");
        opt.value = n;
        opt.textContent = n;
        if (n === defVal) opt.selected = true;
        sel.appendChild(opt);
      }
    }
    syncFontConfig();
  } catch (err) {
    console.warn("Font catalog load failed", err);
  }
}

async function loadVisualCards() {
  try {
    const resp = await fetch("/api/components?category=visual_card");
    const data = await resp.json();
    const list = Array.isArray(data) ? data : (data.components || []);
    for (const item of list) {
      state.visualCards[item.component_id] = item;
      if (!state.compPropsById[item.component_id]) {
        state.compPropsById[item.component_id] = item.example || {};
      }
    }
    selectVisualCard(state.activeCompId);
  } catch (err) {
    console.warn("Visual card load failed", err);
  }
}

function selectVisualCard(cid) {
  try {
    const raw = document.getElementById("compPropsBox").value.trim();
    if (raw) {
      state.compPropsById[state.activeCompId] = JSON.parse(raw);
    }
  } catch (_) {}
  state.activeCompId = cid;
  document.querySelectorAll(".comp-tab").forEach(btn => {
    const active = btn.dataset.comp === cid;
    btn.classList.toggle("sec", !active);
  });
  const card = state.visualCards[cid] || {};
  const propsObj = state.compPropsById[cid] || card.example || { title: cid };
  document.getElementById("compPropsBox").value = JSON.stringify(propsObj, null, 2);
}

async function previewVisualCard() {
  let propsObj = {};
  try {
    propsObj = JSON.parse(document.getElementById("compPropsBox").value || "{}");
    state.compPropsById[state.activeCompId] = propsObj;
  } catch (err) {
    document.getElementById("wbStatus").textContent = "Props JSON 解析失败: " + err.message;
    return;
  }
  const style = document.getElementById("useCustomColors").checked
    ? document.getElementById("hexPrimary").value.trim()
    : (state.recipe.style || "neon_blue");
  const mode = state.recipe.mode || "flagship_3d";
  document.getElementById("wbStatus").textContent = `正在渲染 ${state.activeCompId}...`;
  const resp = await fetch("/api/component/preview", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ component_id: state.activeCompId, props: propsObj, style, mode })
  });
  if (!resp.ok) {
    document.getElementById("wbStatus").textContent = "组件渲染失败: " + (await resp.text());
    return;
  }
  const blob = await resp.blob();
  const img = document.getElementById("componentPreviewImg");
  img.src = URL.createObjectURL(blob);
  img.style.display = "block";
  document.getElementById("componentPreviewHint").style.display = "none";
  document.getElementById("wbStatus").textContent = `已渲染 2x PNG (${state.activeCompId})`;
}

function bindVisualCardToSlide() {
  const slides = getSlidesArray();
  if (!slides.length) {
    document.getElementById("wbStatus").textContent = "请先在大纲中添加或生成页面";
    return;
  }
  let propsObj = {};
  try {
    propsObj = JSON.parse(document.getElementById("compPropsBox").value || "{}");
  } catch (err) {
    document.getElementById("wbStatus").textContent = "Props JSON 无效: " + err.message;
    return;
  }
  const sl = slides[state.selectedSlideIdx] || slides[0];
  sl.visual_component = { component_id: state.activeCompId, props: propsObj };
  sl.component_bindings = {
    ...(sl.component_bindings || {}),
    pic_components: [{ component_id: state.activeCompId, props: propsObj }]
  };
  sl.pin = true;
  sl.pinned = true;
  renderOutline();
  document.getElementById("wbStatus").textContent = `已将 ${state.activeCompId} 绑定到第 ${state.selectedSlideIdx + 1} 页`;
}

function setGalleryView(view) {
  state.galleryView = view;
  document.getElementById("viewSlidesBtn").classList.toggle("sec", view !== "slides");
  document.getElementById("viewDecksBtn").classList.toggle("sec", view !== "decks");
  loadGallery();
}

async function loadGallery() {
  const mode = document.getElementById("galMode").value;
  const scene = document.getElementById("galScene").value;
  const color = document.getElementById("galColor").value;
  const deckId = document.getElementById("galDeckId").value.trim();
  const q = document.getElementById("galQuery").value.trim();
  const hasChart = document.getElementById("galHasChart").checked;
  const hasTable = document.getElementById("galHasTable").checked;
  const box = document.getElementById("galleryContainer");
  const statusEl = document.getElementById("galleryStatus");

  const params = new URLSearchParams();
  if (mode && mode !== "all") params.set("mode", mode);
  if (color && color !== "all") params.set("color_family", color);
  if (q) params.set("q", q);
  params.set("limit", "40");

  try {
    if (state.galleryView === "decks") {
      const resp = await fetch("/api/catalog/decks?" + params.toString());
      const data = await resp.json();
      if (!resp.ok) {
        statusEl.textContent = data.error || `Catalog unavailable (${resp.status})`;
        box.innerHTML = "";
        return;
      }
      const decks = Array.isArray(data) ? data : (data.decks || []);
      state.galleryDecks = decks;
      statusEl.textContent = `共检索到 ${decks.length} 套母版`;
      box.innerHTML = decks.map(d => {
        const did = d.deck_id || d.id || d.name || "";
        const covRef = d.cover_ref || `${did}#p01`;
        return `<div class="gal-card">
          <div class="svg-frame"><img src="/api/catalog/slide-svg?ref=${encodeURIComponent(covRef)}" loading="lazy" alt="${esc(d.name || did)}" /></div>
          <div class="gal-title">${esc(d.name || did)}</div>
          <div class="gal-meta"><span>${esc(d.mode || "")} | ${esc(d.color_family || "")}</span><span>${esc(d.slide_count || d.n_slides || 0)} 页</span></div>
          <div class="gal-actions">
            <button class="btn xs" onclick='filterDeckSlides(${JSON.stringify(did)})'>浏览单页</button>
            <button class="btn xs sec" onclick='setAnchorRef(${JSON.stringify(covRef)})'>设为主锚点</button>
          </div>
        </div>`;
      }).join("");
      return;
    }

    if (scene && scene !== "all") params.set("scene", scene);
    if (deckId) params.set("deck_id", deckId);
    if (hasChart) params.set("has_chart", "true");
    if (hasTable) params.set("has_table", "true");

    const resp = await fetch("/api/catalog/slides?" + params.toString());
    const data = await resp.json();
    if (!resp.ok) {
      statusEl.textContent = data.error || `Catalog unavailable (${resp.status})`;
      box.innerHTML = "";
      return;
    }
    const slides = Array.isArray(data) ? data : (data.slides || []);
    state.gallerySlides = slides;
    statusEl.textContent = `共检索到 ${slides.length} 个模板页面`;
    box.innerHTML = slides.map((s, idx) => {
      const ref = getSlideRef(s);
      const pno = s.page || s.p || s.orig_p || 1;
      const tags = [];
      if (s.charts_count || s.charts || s.has_chart) tags.push("图表");
      if (s.tables_count || s.tables || s.has_table) tags.push("表格");
      return `<div class="gal-card">
        <div class="svg-frame"><img src="/api/catalog/slide-svg?ref=${encodeURIComponent(ref)}" loading="lazy" alt="${esc(ref)}" /></div>
        <div class="gal-title">${esc(s.deck_name || s.deck_id || ref)} (P${esc(pno)})</div>
        <div class="gal-meta">
          <span>${esc(s.scene || "general_layout")} | ${esc(s.color_family || "")}</span>
          <span>${esc(tags.join(" / ") || "矢量排版")}</span>
        </div>
        <div class="gal-actions">
          <button class="btn xs sec" onclick='setAnchorRef(${JSON.stringify(ref)})'>设为主锚点</button>
          <button class="btn xs ok" onclick='appendSlideFromGallery(${idx})'>加入大纲</button>
          <button class="btn xs" onclick='replaceSelectedFromGallery(${idx})'>替换选中页</button>
        </div>
      </div>`;
    }).join("");
  } catch (err) {
    statusEl.textContent = "画廊请求失败: " + err.message;
  }
}

function filterDeckSlides(deckId) {
  document.getElementById("galDeckId").value = deckId;
  setGalleryView("slides");
}

function setAnchorRef(ref) {
  state.recipe.anchor_ref = ref;
  document.getElementById("anchorBadge").textContent = "Anchor: " + ref;
  document.getElementById("anchorBadge").className = "pill pinned";
  document.getElementById("wbStatus").textContent = "已锁定主锚点: " + ref;
}

function makeOutlineItemFromGallery(s, orderIdx) {
  const ref = getSlideRef(s);
  const pno = s.page || s.p || s.orig_p || 1;
  return {
    out_slide: orderIdx,
    ref,
    slide_ref: ref,
    deck_id: s.deck_id || "",
    deck_name: s.deck_name || s.deck_id || "",
    orig_p: pno,
    scene: s.scene || "general_layout",
    target_scene: s.scene || "general_layout",
    hdr: s.summary || s.hdr || "",
    pin: true,
    pinned: true,
    component_bindings: {
      chart_type: "auto",
      show_trend_arrow: "auto",
      show_pedestal: (state.recipe.mode || "flagship_3d") === "flagship_3d",
      pic_components: []
    }
  };
}

function appendSlideFromGallery(idx) {
  const s = state.gallerySlides[idx];
  if (!s) return;
  const slides = getSlidesArray();
  const entry = makeOutlineItemFromGallery(s, slides.length + 1);
  slides.push(entry);
  state.selectedSlideIdx = slides.length - 1;
  renderOutline();
  document.getElementById("wbStatus").textContent = `已加入第 ${slides.length} 页 (${entry.scene})`;
}

function replaceSelectedFromGallery(idx) {
  const s = state.gallerySlides[idx];
  if (!s) return;
  const slides = getSlidesArray();
  if (!slides.length) {
    appendSlideFromGallery(idx);
    return;
  }
  const targetIdx = Math.max(0, Math.min(slides.length - 1, state.selectedSlideIdx));
  const cur = slides[targetIdx];
  const ref = getSlideRef(s);
  const pno = s.page || s.p || s.orig_p || cur.orig_p || 1;
  slides[targetIdx] = {
    ...cur,
    ref,
    slide_ref: ref,
    deck_id: s.deck_id || cur.deck_id,
    deck_name: s.deck_name || s.deck_id || cur.deck_name,
    orig_p: pno,
    scene: cur.scene || s.scene || "general_layout",
    target_scene: cur.target_scene || s.scene || "general_layout",
    hdr: s.summary || s.hdr || cur.hdr || "",
    pin: true,
    pinned: true
  };
  if (ref !== getSlideRef(cur)) {
    delete slides[targetIdx].slot_overrides;
    state.lastContract = null;
  }
  delete state.alternativesByIdx[targetIdx];
  renderOutline();
  document.getElementById("wbStatus").textContent = `已替换为 ${ref} 并锁定 (Pinned)`;
}

async function registerByotTemplate() {
  const pathVal = document.getElementById("byotPath").value.trim();
  const nameVal = document.getElementById("byotName").value.trim();
  const modeVal = document.getElementById("byotMode").value;
  const statusEl = document.getElementById("byotStatus");

  if (!pathVal) {
    statusEl.textContent = "请输入本机 .pptx 路径, 或直接拖拽文件到上方上传区";
    return;
  }
  const payload = { pptx_path: pathVal, mode: modeVal };
  if (nameVal) payload.name = nameVal;

  statusEl.textContent = "正在注册本机母版...";
  const resp = await fetch("/api/vault/register", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload)
  });
  const data = await resp.json();
  if (!resp.ok) {
    statusEl.textContent = "注册失败: " + (data.error || resp.status);
    return;
  }
  statusEl.textContent = "本机母版导入成功! 已加入画廊";
  await loadGallery();
}

function renderOutline() {
  const slides = getSlidesArray();
  const listEl = document.getElementById("outlineList");
  if (!slides.length) {
    listEl.innerHTML = `<div style="font-size:12px;color:var(--muted);padding:12px;text-align:center;">暂无页面。可上传自有 .pptx 模板 1:1 载入, 点击右上 "自动生成大纲", 或从左侧画廊点击 "加入大纲"。</div>`;
    syncSlideInspector();
    return;
  }
  if (state.selectedSlideIdx >= slides.length) state.selectedSlideIdx = slides.length - 1;
  if (state.selectedSlideIdx < 0) state.selectedSlideIdx = 0;

  listEl.innerHTML = slides.map((sl, idx) => {
    const ref = getSlideRef(sl);
    const isPinned = Boolean(sl.pin ?? sl.pinned);
    const badgeCls = isPinned ? "pinned" : "auto";
    const badgeTxt = isPinned ? "Pinned" : "Auto";
    const scene = sl.target_scene || sl.scene || "general_layout";
    const alts = state.alternativesByIdx[idx];
    const altHtml = Array.isArray(alts) ? `<div class="alt-strip">${
      alts.map((a, aIdx) => {
        const aref = getSlideRef(a);
        return `<div class="alt-card" onclick="event.stopPropagation();applyAlternative(${idx},${aIdx})">
          <div class="svg-frame"><img src="/api/catalog/slide-svg?ref=${encodeURIComponent(aref)}" loading="lazy" alt="${esc(aref)}" /></div>
          <div style="margin-top:3px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${esc(a.deck_name || aref)} P${esc(a.page || a.p || a.orig_p || 1)}</div>
        </div>`;
      }).join("")
    }</div>` : "";

    const extraTags = [];
    const cb = sl.component_bindings || {};
    const ctTag = (sl.chart_override && sl.chart_override.chart_type) || (cb.chart_type && cb.chart_type !== "auto" ? cb.chart_type : "");
    if (ctTag) extraTags.push(ctTag);
    if (sl.visual_component && sl.visual_component.component_id) extraTags.push(sl.visual_component.component_id);

    return `<div class="outline-item ${idx === state.selectedSlideIdx ? "selected" : ""}" onclick="selectOutlineSlide(${idx})">
      <div class="outline-head">
        <div class="thumb-mini">${ref ? `<img src="/api/catalog/slide-svg?ref=${encodeURIComponent(ref)}" loading="lazy" alt="${esc(ref)}" />` : ""}</div>
        <div style="flex:1;min-width:0;">
          <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">
            <strong>#${String(idx + 1).padStart(2, "0")}</strong>
            <span class="pill">${esc(scene)}</span>
            <span class="pill ${badgeCls}">${badgeTxt}</span>
            ${extraTags.map(t => `<span class="pill ok">${esc(t)}</span>`).join("")}
          </div>
          <div style="font-size:11px;color:var(--muted);margin-top:3px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">
            ${esc(sl.deck_name || ref || "Auto Slot")} ${sl.hdr ? "| " + esc(sl.hdr) : ""}
          </div>
        </div>
        <div style="display:flex;gap:4px;flex-wrap:wrap;">
          <button class="btn xs sec" onclick="event.stopPropagation();toggleSlidePin(${idx})">${isPinned ? "解锁 Auto" : "锁定 Pin"}</button>
          <button class="btn xs" onclick="event.stopPropagation();loadAlternatives(${idx})">备选推荐 Top-N</button>
          <button class="btn xs sec" onclick="event.stopPropagation();moveOutlineSlide(${idx},-1)">↑</button>
          <button class="btn xs sec" onclick="event.stopPropagation();moveOutlineSlide(${idx},1)">↓</button>
          <button class="btn xs sec" onclick="event.stopPropagation();removeOutlineSlide(${idx})">×</button>
        </div>
      </div>
      ${altHtml}
    </div>`;
  }).join("");

  syncSlideInspector();
}

function selectOutlineSlide(idx) {
  state.selectedSlideIdx = idx;
  renderOutline();
}

function toggleSlidePin(idx) {
  const slides = getSlidesArray();
  if (!slides[idx]) return;
  const nextVal = !Boolean(slides[idx].pin ?? slides[idx].pinned);
  slides[idx].pin = nextVal;
  slides[idx].pinned = nextVal;
  renderOutline();
}

function renumberOutline(slides) {
  // Slot IDs contain the output page number. Keep edits on the moved slide.
  slides.forEach((slide, i) => {
    slide.out_slide = i + 1;
    if (!slide.slot_overrides) return;
    const prefix = "s" + String(i + 1).padStart(2, "0") + "_";
    slide.slot_overrides = Object.fromEntries(Object.entries(slide.slot_overrides).map(
      ([key, value]) => [key.replace(/^s[0-9]+_/, prefix), value]
    ));
  });
  state.lastContract = null;
  state.alternativesByIdx = {};
}

function moveOutlineSlide(idx, delta) {
  const slides = getSlidesArray();
  const next = idx + delta;
  if (next < 0 || next >= slides.length) return;
  const tmp = slides[idx];
  slides[idx] = slides[next];
  slides[next] = tmp;
  renumberOutline(slides);
  state.selectedSlideIdx = next;
  renderOutline();
}

function removeOutlineSlide(idx) {
  const slides = getSlidesArray();
  slides.splice(idx, 1);
  renumberOutline(slides);
  renderOutline();
}

async function loadAlternatives(idx) {
  if (state.alternativesByIdx[idx]) {
    delete state.alternativesByIdx[idx];
    renderOutline();
    return;
  }
  const slides = getSlidesArray();
  const sl = slides[idx];
  if (!sl) return;
  if (Array.isArray(sl.alternatives) && sl.alternatives.length) {
    state.alternativesByIdx[idx] = sl.alternatives.slice(0, 6);
    renderOutline();
    return;
  }
  const scene = sl.target_scene || sl.scene || "general_layout";
  const mode = state.recipe.mode || "flagship_3d";
  const resp = await fetch(`/api/catalog/slides?mode=${encodeURIComponent(mode)}&scene=${encodeURIComponent(scene)}&limit=6`);
  const data = await resp.json();
  if (!resp.ok) {
    document.getElementById("wbStatus").textContent = data.error || "备选推荐加载失败";
    return;
  }
  state.alternativesByIdx[idx] = Array.isArray(data) ? data : (data.slides || []);
  renderOutline();
}

function applyAlternative(slideIdx, altIdx) {
  const slides = getSlidesArray();
  const alts = state.alternativesByIdx[slideIdx] || [];
  const picked = alts[altIdx];
  if (!slides[slideIdx] || !picked) return;
  const ref = getSlideRef(picked);
  if (ref !== getSlideRef(slides[slideIdx])) {
    delete slides[slideIdx].slot_overrides;
    state.lastContract = null;
  }
  slides[slideIdx] = {
    ...slides[slideIdx],
    ref,
    slide_ref: ref,
    deck_id: picked.deck_id || slides[slideIdx].deck_id,
    deck_name: picked.deck_name || picked.deck_id || slides[slideIdx].deck_name,
    orig_p: picked.page || picked.p || picked.orig_p || slides[slideIdx].orig_p,
    hdr: picked.summary || picked.hdr || slides[slideIdx].hdr || "",
    pin: true,
    pinned: true
  };
  delete state.alternativesByIdx[slideIdx];
  state.selectedSlideIdx = slideIdx;
  renderOutline();
  document.getElementById("wbStatus").textContent = `第 ${slideIdx + 1} 页已切换为备选 ${ref}`;
}

function renderSlotEditor() {
  const idx = state.selectedSlideIdx;
  const slide = getSlidesArray()[idx];
  const slots = state.lastContract?.slides?.[idx]?.slots;
  const fields = document.getElementById("slotFields");
  const status = document.getElementById("slotStatus");
  fields.replaceChildren();
  fields.scrollTop = 0;
  document.getElementById("slotTitle").textContent = slide ? `第 ${idx + 1} 页文字` : "本页文字";
  document.getElementById("loadSlots").hidden = !slide || Boolean(slots);
  if (!slide || !slots?.length) {
    status.textContent = !slide ? "请先载入模板或在大纲中添加页面。" :
      slots ? "本页没有可编辑的文字槽位。" : "读取当前版式的文字后即可编辑。";
    return;
  }
  function updateCount() {
    const count = Object.keys(slide.slot_overrides || {}).length;
    status.textContent = `共 ${slots.length} 个槽位，已修改 ${count} 个。导出时请选择“应用组件与槽位并导出 PPTX”。`;
  }
  for (const slot of slots) {
    const id = slot.slot_id;
    const original = slot.text ?? "";
    const value = slide.slot_overrides?.[id] ?? original;
    const multiline = value.includes("\n") || value.length > 45 || slot.role_hint === "body";
    const row = document.createElement("div");
    row.className = "slot-field";
    const label = document.createElement("label");
    label.htmlFor = "slot-" + id;
    const code = document.createElement("code");
    code.textContent = id;
    label.append(code, `[${slot.role_hint || "text"}]`);
    const input = document.createElement(multiline ? "textarea" : "input");
    if (multiline) input.rows = 3;
    else input.type = "text";
    input.id = label.htmlFor;
    input.name = id;
    input.value = value;
    const reset = document.createElement("button");
    reset.type = "button";
    reset.textContent = "还原";
    reset.setAttribute("aria-label", "还原 " + id);
    const header = document.createElement("div");
    header.className = "slot-heading";
    header.append(label, reset);
    function markChanged() {
      reset.disabled = input.value === original;
      row.classList.toggle("changed", !reset.disabled);
    }
    input.oninput = () => {
      slide.slot_overrides ??= {};
      if (input.value === original) delete slide.slot_overrides[id];
      else slide.slot_overrides[id] = input.value;
      markChanged();
      updateCount();
    };
    reset.onclick = () => {
      input.value = original;
      input.oninput();
      input.focus();
    };
    markChanged();
    row.append(header, input);
    fields.append(row);
  }
  updateCount();
}

function syncSlideInspector() {
  renderSlotEditor();
  const slides = getSlidesArray();
  const sl = slides[state.selectedSlideIdx];
  const cb = (sl && sl.component_bindings) || {};
  const cfg = (sl && sl.chart_override) || {};
  const ctVal = cfg.chart_type || (cb.chart_type && cb.chart_type !== "auto" ? cb.chart_type : "");
  document.getElementById("chartTypeSelect").value = ctVal;
  document.getElementById("chartPeakCallout").value = typeof cfg.peak_callout === "string" ? cfg.peak_callout : "";
  const taVal = cfg.show_trend_arrow !== undefined ? cfg.show_trend_arrow : cb.show_trend_arrow;
  const pdVal = cfg.show_pedestal !== undefined ? cfg.show_pedestal : cb.show_pedestal;
  document.getElementById("chartTrendArrow").checked = taVal !== false;
  document.getElementById("chartPedestal").checked = pdVal !== false;
}

function applyChartOverrideToSelected() {
  const slides = getSlidesArray();
  const sl = slides[state.selectedSlideIdx];
  if (!sl) return;
  const ct = document.getElementById("chartTypeSelect").value;
  const peakTxt = document.getElementById("chartPeakCallout").value.trim();
  const trendArrow = document.getElementById("chartTrendArrow").checked;
  const pedestal = document.getElementById("chartPedestal").checked;
  sl.component_bindings = {
    ...(sl.component_bindings || {}),
    chart_type: ct || "auto",
    show_trend_arrow: trendArrow,
    show_pedestal: pedestal
  };
  if (!ct && !peakTxt && trendArrow && pedestal) {
    delete sl.chart_override;
  } else {
    sl.chart_override = {
      chart_type: ct || "cylinder_3d",
      show_trend_arrow: trendArrow,
      show_pedestal: pedestal,
      ...(peakTxt ? { peak_callout: peakTxt } : {})
    };
  }
  renderOutline();
}

function clearChartOverride() {
  const slides = getSlidesArray();
  const sl = slides[state.selectedSlideIdx];
  if (sl) {
    delete sl.chart_override;
    if (sl.component_bindings) {
      sl.component_bindings.chart_type = "auto";
      sl.component_bindings.show_trend_arrow = "auto";
    }
  }
  renderOutline();
}

function syncHexFromPicker(suffix) {
  const val = document.getElementById("pick" + suffix).value.toUpperCase();
  document.getElementById("hex" + suffix).value = val;
  syncStyleConfig();
}

function syncPickerFromHex(suffix) {
  let val = document.getElementById("hex" + suffix).value.trim().toUpperCase();
  if (!val.startsWith("#")) val = "#" + val;
  if (/^#[0-9A-F]{6}$/.test(val)) {
    document.getElementById("pick" + suffix).value = val;
    document.getElementById("hex" + suffix).value = val;
    syncStyleConfig();
  }
}

function syncStyleConfig() {
  const customOn = document.getElementById("useCustomColors").checked;
  if (customOn) {
    state.recipe.custom_palette = {
      mode: state.recipe.mode || "flagship_3d",
      primary: document.getElementById("hexPrimary").value.trim(),
      accent: document.getElementById("hexAccent").value.trim(),
      stage_bg: document.getElementById("hexStageBg").value.trim()
    };
  } else {
    state.recipe.custom_palette = null;
  }
}

function syncFontConfig() {
  state.recipe.font_profile = {
    ...(state.recipe.font_profile || {}),
    display_ea: document.getElementById("fontDisplay").value,
    heading_ea: document.getElementById("fontHeading").value,
    body_ea: document.getElementById("fontBody").value,
    body_latin: document.getElementById("fontLatin").value
  };
}

function syncRecipeMeta() {
  state.recipe.topic = document.getElementById("wbTopic").value.trim() || "OpenPPT Deck";
  state.recipe.mode = document.getElementById("wbMode").value;
  const chRaw = document.getElementById("wbChapters").value;
  const chList = chRaw.split(/[,;\n]+/).map(x => x.trim()).filter(Boolean);
  state.recipe.chapters = chList.length ? chList : null;
  state.recipe.harmonize_shell = document.getElementById("wbHarmonizeShell").checked;
  const kbEl = document.getElementById("keepBrandingCheck");
  if (kbEl && state.recipe.keep_branding !== undefined) {
    state.recipe.keep_branding = kbEl.checked;
  }
  syncStyleConfig();
  syncFontConfig();
}

function loadRecipeIntoState(recipeObj, contract = null) {
  state.lastContract = contract;
  const cloned = JSON.parse(JSON.stringify(recipeObj || {}));
  state.recipe = {
    ...state.recipe,
    ...cloned
  };
  document.getElementById("wbTopic").value = state.recipe.topic || "";
  if (state.recipe.mode) document.getElementById("wbMode").value = state.recipe.mode;
  if (Array.isArray(state.recipe.chapters)) {
    document.getElementById("wbChapters").value = state.recipe.chapters.join(", ");
  }
  if (typeof state.recipe.harmonize_shell === "boolean") {
    document.getElementById("wbHarmonizeShell").checked = state.recipe.harmonize_shell;
  }
  if (typeof state.recipe.keep_branding === "boolean") {
    document.getElementById("keepBrandingCheck").checked = state.recipe.keep_branding;
  }
  if (state.recipe.anchor_ref) {
    document.getElementById("anchorBadge").textContent = "Anchor: " + state.recipe.anchor_ref;
    document.getElementById("anchorBadge").className = "pill pinned";
  }
  const activeStyle = state.palettes[state.recipe.style] ? state.recipe.style : state.recipe.resolved_style;
  const custom = state.recipe.custom_palette;
  const customToggle = document.getElementById("useCustomColors");
  customToggle.checked = false;
  if (activeStyle && state.palettes[activeStyle]) {
    const prevStyle = state.recipe.style;
    selectPalettePreset(activeStyle, state.palettes[activeStyle]);
    if (prevStyle === "auto") state.recipe.style = "auto";
  }
  if (custom) {
    customToggle.checked = true;
    for (const [suffix, hex] of [["Primary", custom.primary], ["Accent", custom.accent], ["StageBg", custom.stage_bg]]) {
      if (!hex) continue;
      document.getElementById("pick" + suffix).value = hex;
      document.getElementById("hex" + suffix).value = hex;
    }
    state.recipe.custom_palette = custom;
  }
  state.selectedSlideIdx = 0;
  state.alternativesByIdx = {};
  renderOutline();
}

async function draftIntoCenter() {
  syncRecipeMeta();
  document.getElementById("wbStatus").textContent = "正在生成可控配方草案...";
  const resp = await fetch("/api/recipe/draft", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      topic: state.recipe.topic,
      mode: state.recipe.mode,
      style: state.recipe.style || "auto",
      chapters: state.recipe.chapters,
      anchor_ref: state.recipe.anchor_ref
    })
  });
  const data = await resp.json();
  if (!resp.ok) {
    document.getElementById("wbStatus").textContent = data.error || "草案生成失败";
    document.getElementById("workbenchOutput").textContent = JSON.stringify(data, null, 2);
    return;
  }
  const recipeOut = data.recipe || data;
  loadRecipeIntoState(recipeOut);
  document.getElementById("wbStatus").textContent = `草案就绪: ${getSlidesArray().length} 页`;
  document.getElementById("workbenchOutput").textContent = JSON.stringify(state.recipe, null, 2);
}

function buildFinalRecipePayload() {
  syncRecipeMeta();
  return JSON.parse(JSON.stringify(state.recipe));
}

function exportRecipeJson() {
  const payload = buildFinalRecipePayload();
  const txt = JSON.stringify(payload, null, 2);
  document.getElementById("workbenchOutput").textContent = txt;
  triggerDownload(new Blob([txt], { type: "application/json" }), "recipe.json");
  document.getElementById("wbStatus").textContent = "已导出 recipe.json";
}

async function previewRecipeContract() {
  const recipe = buildFinalRecipePayload();
  const currentSlides = getSlidesArray().slice();
  document.getElementById("slotStatus").textContent = "正在读取文字槽位...";
  document.getElementById("wbStatus").textContent = "正在组装并提取 Contract...";
  const resp = await fetch("/api/recipe/compose", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ recipe, download: false })
  });
  const data = await resp.json();
  if (!currentSlides.every((slide, idx) => getSlidesArray()[idx] === slide)) return;
  if (resp.ok && data.contract) {
    state.lastContract = data.contract;
    renderSlotEditor();
  } else {
    document.getElementById("slotStatus").textContent = data.error || "读取失败，请重试。";
  }
  document.getElementById("workbenchOutput").textContent = JSON.stringify(data, null, 2);
  document.getElementById("wbStatus").textContent = resp.ok ? "Contract 预览已生成" : ("生成失败: " + (data.error || resp.status));
}

async function composeAndDownloadPptx() {
  const recipe = buildFinalRecipePayload();
  document.getElementById("wbStatus").textContent = "正在组装 OOXML PPTX...";
  const resp = await fetch("/api/recipe/compose", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ recipe, download: true })
  });
  if (!resp.ok) {
    const errTxt = await resp.text();
    document.getElementById("workbenchOutput").textContent = errTxt;
    document.getElementById("wbStatus").textContent = "组装失败";
    return;
  }
  const blob = await resp.blob();
  triggerDownload(blob, "openppt_controllable.pptx");
  document.getElementById("wbStatus").textContent = "已下载 openppt_controllable.pptx";
}

function buildRewriteSpec(recipe, contract) {
  const slideSpecs = {};
  const slides = recipe.slides || recipe.sequence || [];
  for (const cSlide of (contract.slides || [])) {
    const sNum = String(cSlide.slide);
    const uiSlide = slides[Number(cSlide.slide) - 1] || {};
    const entry = { slots: { ...uiSlide.slot_overrides } };
    if (uiSlide.visual_component && Array.isArray(cSlide.replaceable_pics) && cSlide.replaceable_pics.length) {
      const targetPic = cSlide.replaceable_pics.find(p => p.role === "content_photo") || cSlide.replaceable_pics[0];
      entry.pics = {
        [String(targetPic.pic_idx)]: {
          component: uiSlide.visual_component.component_id,
          props: uiSlide.visual_component.props || {}
        }
      };
    }
    if (uiSlide.chart_override && Array.isArray(cSlide.charts) && cSlide.charts.length) {
      entry.charts = { "0": uiSlide.chart_override };
    }
    slideSpecs[sNum] = entry;
  }
  return {
    mode: recipe.mode || "flagship_3d",
    style: recipe.style || "neon_blue",
    keep_branding: Boolean(recipe.keep_branding),
    font_profile: recipe.font_profile || undefined,
    slides: slideSpecs
  };
}

async function rewriteExportPptx() {
  const recipe = buildFinalRecipePayload();
  const currentSlides = getSlidesArray().slice();
  document.getElementById("wbStatus").textContent = "正在提取契约并应用组件与文字...";
  const prepResp = await fetch("/api/recipe/compose", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ recipe, download: false })
  });
  const prepData = await prepResp.json();
  if (!prepResp.ok || !prepData.contract) {
    document.getElementById("workbenchOutput").textContent = JSON.stringify(prepData, null, 2);
    document.getElementById("wbStatus").textContent = "前置契约提取失败";
    return;
  }
  if (currentSlides.every((slide, idx) => getSlidesArray()[idx] === slide)) {
    state.lastContract = prepData.contract;
    renderSlotEditor();
  }
  const rewriteSpec = buildRewriteSpec(recipe, prepData.contract);
  const rwResp = await fetch("/api/recipe/rewrite-export", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ recipe, rewrite_spec: rewriteSpec })
  });
  if (!rwResp.ok) {
    const errTxt = await rwResp.text();
    document.getElementById("workbenchOutput").textContent = errTxt;
    document.getElementById("wbStatus").textContent = "重写导出失败";
    return;
  }
  const blob = await rwResp.blob();
  triggerDownload(blob, "openppt_rewritten.pptx");
  document.getElementById("wbStatus").textContent = "已下载组件重写版 openppt_rewritten.pptx";
}

function readAutoInputs() {
  const topic = document.getElementById("autoTopic").value.trim() || "OpenPPT 自动组卷演示";
  const mode = document.getElementById("autoMode").value;
  const style = document.getElementById("autoStyle").value || "auto";
  const chapters = document.getElementById("autoChapters").value.split(/[,;\n]+/).map(x => x.trim()).filter(Boolean);
  const scenesRaw = document.getElementById("autoScenes").value.trim();
  const scenes = scenesRaw ? scenesRaw.split(/[,;\s]+/).map(x => x.trim()).filter(Boolean) : null;
  return { topic, mode, style, chapters, scenes };
}

async function autoDraftIntoWorkbench() {
  const req = readAutoInputs();
  document.getElementById("autoStatus").textContent = "正在智能规划草案...";
  const resp = await fetch("/api/recipe/draft", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(req)
  });
  const data = await resp.json();
  document.getElementById("autoOutput").textContent = JSON.stringify(data, null, 2);
  if (!resp.ok) {
    document.getElementById("autoStatus").textContent = "草案生成失败: " + (data.error || resp.status);
    return;
  }
  loadRecipeIntoState(data.recipe || data);
  switchTrack("trackB");
  document.getElementById("wbStatus").textContent = "已从 Track A 导入自动组卷草案";
}

async function autoPreviewContract() {
  const req = readAutoInputs();
  document.getElementById("autoStatus").textContent = "正在生成草案并提取契约...";
  const dResp = await fetch("/api/recipe/draft", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(req)
  });
  const dData = await dResp.json();
  if (!dResp.ok) {
    document.getElementById("autoOutput").textContent = JSON.stringify(dData, null, 2);
    document.getElementById("autoStatus").textContent = "草案生成失败";
    return;
  }
  const cResp = await fetch("/api/recipe/compose", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ recipe: dData.recipe || dData, download: false })
  });
  const cData = await cResp.json();
  document.getElementById("autoOutput").textContent = JSON.stringify(cData, null, 2);
  document.getElementById("autoStatus").textContent = cResp.ok ? "契约预览完成" : "契约提取失败";
}

async function autoComposeDownload() {
  const req = readAutoInputs();
  document.getElementById("autoStatus").textContent = "正在智能组卷并打包 .pptx...";
  const dResp = await fetch("/api/recipe/draft", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(req)
  });
  const dData = await dResp.json();
  if (!dResp.ok) {
    document.getElementById("autoOutput").textContent = JSON.stringify(dData, null, 2);
    document.getElementById("autoStatus").textContent = "草案生成失败";
    return;
  }
  const cResp = await fetch("/api/recipe/compose", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ recipe: dData.recipe || dData, download: true })
  });
  if (!cResp.ok) {
    document.getElementById("autoOutput").textContent = await cResp.text();
    document.getElementById("autoStatus").textContent = "PPTX 打包失败";
    return;
  }
  const blob = await cResp.blob();
  triggerDownload(blob, "openppt_auto.pptx");
  document.getElementById("autoStatus").textContent = "已下载 openppt_auto.pptx";
}

async function auditOnly() {
  const brief = JSON.parse(document.getElementById("briefBox").value);
  const r = await fetch("/api/build", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ brief })
  });
  const data = await r.json();
  document.getElementById("reportBox").textContent = JSON.stringify(data.report || data, null, 2);
}

async function buildAndDownload() {
  const brief = JSON.parse(document.getElementById("briefBox").value);
  const r = await fetch("/api/export", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ brief })
  });
  if (!r.ok) {
    document.getElementById("reportBox").textContent = await r.text();
    return;
  }
  const blob = await r.blob();
  triggerDownload(blob, "openppt_deck.pptx");
}

initStudio();
</script>
</body>
</html>
"""


def _send_bytes(
    req: BaseHTTPRequestHandler,
    status: int,
    content_type: str,
    raw: bytes,
    *,
    filename: str | None = None,
    cache_control: str | None = None,
) -> None:
    req.send_response(status)
    req.send_header("Content-Type", content_type)
    req.send_header("Content-Length", str(len(raw)))
    if filename:
        req.send_header("Content-Disposition", f'attachment; filename="{filename}"')
    if cache_control:
        req.send_header("Cache-Control", cache_control)
    req.end_headers()
    req.wfile.write(raw)


def _send_json(
    req: BaseHTTPRequestHandler,
    status: int,
    obj: object,
    *,
    cache_control: str | None = None,
) -> None:
    raw = json.dumps(obj, ensure_ascii=False).encode("utf-8")
    _send_bytes(req, status, "application/json; charset=utf-8", raw, cache_control=cache_control)


def _require_fn(req: BaseHTTPRequestHandler, name: str) -> Any | None:
    fn = _resolve_control_fn(name)
    if fn is None:
        _send_json(
            req,
            HTTPStatus.SERVICE_UNAVAILABLE,
            {
                "error": f"openppt.control.{name} is not installed or available yet",
                "code": "CONTROL_UNAVAILABLE",
            },
        )
        return None
    return fn


def _read_raw_body(req: BaseHTTPRequestHandler, max_bytes: int) -> bytes | None:
    raw_len = req.headers.get("Content-Length", "0") or "0"
    try:
        length = int(raw_len)
    except ValueError:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": "Invalid Content-Length header"})
        return None
    if length <= 0 or length > max_bytes:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": "Invalid payload size"})
        return None
    return req.rfile.read(length)


def _read_json_body(req: BaseHTTPRequestHandler, max_bytes: int = _MAX_POST_BODY_BYTES) -> dict[str, Any] | None:
    raw = _read_raw_body(req, max_bytes)
    if raw is None:
        return None
    try:
        body = json.loads(raw.decode("utf-8"))
    except Exception as exc:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": f"Invalid JSON body: {exc}"})
        return None
    if not isinstance(body, dict):
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": "Request JSON body must be an object"})
        return None
    return body


def _handle_info(req: BaseHTTPRequestHandler) -> None:
    pal_out = {
        k: {
            "mode": v.mode,
            "stage_bg": v.stage_bg,
            "primary": v.primary,
            "accent": v.accent,
            "highlight": v.highlight,
        }
        for k, v in PALETTES.items()
    }
    _, fonts_count = _get_catalog_fonts_payload()
    components = list_components()
    scenes_meta = [
        {"id": k, "label": _strip_middle_dots(v)}
        for k, v in SCENE_LABELS_ZH.items()
    ]
    from .control.agent_bridge import detect_local_cli_agents

    _send_json(
        req,
        HTTPStatus.OK,
        {
            "version": "0.1.0",
            "palettes": pal_out,
            "motifs_count": len(load_motifs_index()),
            "priors": load_priors(),
            "fonts_count": fonts_count,
            "components_count": len(components),
            "chart_types": list(CHART_TYPES_ALL),
            "scenes": scenes_meta,
            "control_ready": _try_import_control() is not None,
            "agent_connection": {
                "requires_api_key": False,
                "default_session": "active",
                "local_cli_agents": detect_local_cli_agents(),
            },
        },
    )


def _handle_catalog_decks(req: BaseHTTPRequestHandler, qs: dict[str, list[str]]) -> None:
    from .studio_templates import remember_decks

    fn = _require_fn(req, "list_catalog_decks")
    if fn is None:
        return
    try:
        raw_mode = _clean_opt_str(qs.get("mode", [None])[0])
        custom_only = bool(raw_mode and raw_mode.lower() == "custom")
        mode = None if custom_only else raw_mode
        color_family = _clean_opt_str(qs.get("color_family", [None])[0])
        query = _clean_opt_str(qs.get("q", qs.get("query", [None]))[0], ignore_all=False)
        limit = _parse_opt_int(qs.get("limit", [None])[0], 60, min_val=1, max_val=500)
        eff_limit = 500 if custom_only else limit
        res = _call_compat(
            fn,
            mode=mode,
            color_family=color_family,
            query=query,
            limit=eff_limit,
        )
        if isinstance(res, dict):
            if custom_only and isinstance(res.get("decks"), list):
                filtered = [
                    d for d in res["decks"]
                    if d.get("source") == "custom" or str(d.get("deck_id", "")).startswith("custom:")
                ][:limit]
                res = {**res, "decks": filtered, "count": len(filtered)}
            remember_decks(req.server, res.get("decks") or [])
            _send_json(req, HTTPStatus.OK, res)
        else:
            decks = list(res or [])
            if custom_only:
                decks = [
                    d for d in decks
                    if d.get("source") == "custom" or str(d.get("deck_id", "")).startswith("custom:")
                ][:limit]
            remember_decks(req.server, decks)
            _send_json(req, HTTPStatus.OK, {"decks": decks, "count": len(decks)})
    except Exception as exc:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": str(exc)})


def _handle_catalog_slides(req: BaseHTTPRequestHandler, qs: dict[str, list[str]]) -> None:
    fn = _require_fn(req, "search_catalog_slides")
    if fn is None:
        return
    try:
        raw_mode = _clean_opt_str(qs.get("mode", [None])[0])
        custom_only = bool(raw_mode and raw_mode.lower() == "custom")
        mode = None if custom_only else raw_mode
        scene = _clean_opt_str(qs.get("scene", [None])[0])
        deck_id = _clean_opt_str(qs.get("deck_id", [None])[0], ignore_all=False)
        color_family = _clean_opt_str(qs.get("color_family", [None])[0])
        has_chart = _parse_opt_bool(qs.get("has_chart", [None])[0])
        has_table = _parse_opt_bool(qs.get("has_table", [None])[0])
        query = _clean_opt_str(qs.get("q", qs.get("query", [None]))[0], ignore_all=False)
        limit = _parse_opt_int(qs.get("limit", [None])[0], 60, min_val=1, max_val=300)
        eff_limit = 300 if custom_only else limit
        res = _call_compat(
            fn,
            mode=mode,
            scene=scene,
            deck_id=deck_id,
            color_family=color_family,
            has_chart=has_chart,
            has_table=has_table,
            query=query,
            limit=eff_limit,
        )
        if isinstance(res, dict):
            if custom_only and isinstance(res.get("slides"), list):
                filtered = [
                    s for s in res["slides"]
                    if str(s.get("deck_id", "")).startswith("custom:")
                ][:limit]
                res = {**res, "slides": filtered, "count": len(filtered)}
            _send_json(req, HTTPStatus.OK, res)
        else:
            slides = list(res or [])
            if custom_only:
                slides = [
                    s for s in slides
                    if str(s.get("deck_id", "")).startswith("custom:")
                ][:limit]
            _send_json(req, HTTPStatus.OK, {"slides": slides, "count": len(slides)})
    except Exception as exc:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": str(exc)})


def _handle_template_asset(req: BaseHTTPRequestHandler, qs: dict[str, list[str]], *, cover: bool) -> None:
    from .studio_templates import catalog_deck, commercial_sheet, embedded_cover, presentation_copy, remember_decks

    try:
        deck_id = qs.get("deck_id", [""])[0]
        paths = getattr(req.server, "studio_paths", {})
        if cover and deck_id in paths:
            raw_path = paths[deck_id]
        else:
            raw_path = catalog_deck(deck_id, download=not cover).get("pptx_path")
            if raw_path:
                remember_decks(req.server, [{"deck_id": deck_id, "source_path": raw_path}])
        if cover:
            photo = None
            if qs.get("sheet", [""])[0] == "1":
                photo = commercial_sheet(deck_id)
            elif raw_path:
                path = Path(raw_path)
                photo = embedded_cover(path, path.stat().st_mtime_ns)
            if photo:
                _send_bytes(req, HTTPStatus.OK, *photo, cache_control="private, max-age=300")
            else:
                _send_bytes(req, HTTPStatus.NO_CONTENT, "image/jpeg", b"", cache_control="no-store")
            return
        if not raw_path:
            _send_json(req, HTTPStatus.SERVICE_UNAVAILABLE, {"error": "模板暂时无法下载，请检查网络或切换到已缓存模板。"})
            return
        keep = _parse_opt_bool(qs.get("keep_branding", [None])[0]) is True
        _send_bytes(req, HTTPStatus.OK, "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    presentation_copy(Path(raw_path), keep_branding=keep), cache_control="private, no-store")
    except (BrokenPipeError, ConnectionResetError):
        return
    except (ValueError, FileNotFoundError, KeyError, IndexError):
        _send_json(req, HTTPStatus.NOT_FOUND, {"error": "未找到模板，请刷新目录。"})
    except Exception:
        _send_json(req, HTTPStatus.BAD_GATEWAY, {"error": "暂时无法读取模板，请稍后重试。"})


def _handle_slide_svg(req: BaseHTTPRequestHandler, qs: dict[str, list[str]]) -> None:
    ref = _clean_opt_str(qs.get("ref", [None])[0], ignore_all=False)
    if not ref:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": "Missing required query parameter: ref"})
        return
    fn = _require_fn(req, "render_slide_wireframe_svg")
    if fn is None:
        return
    try:
        if _parse_opt_bool(qs.get("cached_only", [None])[0]):
            from .control.catalog import render_slide_wireframe_svg
            svg_out = render_slide_wireframe_svg(ref, fetch_cloud=False)
        else:
            svg_out = fn(ref)
        svg_str = svg_out.decode("utf-8") if isinstance(svg_out, (bytes, bytearray)) else str(svg_out)
        svg_str = _strip_middle_dots(svg_str)
        _send_bytes(
            req,
            HTTPStatus.OK,
            "image/svg+xml; charset=utf-8",
            svg_str.encode("utf-8"),
            cache_control="public, max-age=300",
        )
    except (KeyError, FileNotFoundError) as exc:
        _send_json(req, HTTPStatus.NOT_FOUND, {"error": str(exc)})
    except Exception as exc:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": str(exc)})


def _handle_vault_inspect(req: BaseHTTPRequestHandler, qs: dict[str, list[str]]) -> None:
    deck_id = _clean_opt_str(qs.get("deck_id", [None])[0], ignore_all=False)
    if not deck_id:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": "Missing required query parameter: deck_id"})
        return
    fn = _require_fn(req, "inspect_template_deck")
    if fn is None:
        return
    try:
        kb = _parse_opt_bool(qs.get("keep_branding", [None])[0])
        kw: dict[str, Any] = {}
        if kb is not None:
            kw["keep_branding"] = kb
        inspected = _call_compat(fn, deck_id, **kw)
        if not isinstance(inspected, dict):
            _send_json(req, HTTPStatus.OK, {"deck": {"deck_id": deck_id}, "result": inspected})
            return
        _send_json(
            req,
            HTTPStatus.OK,
            {
                "deck": inspected.get("deck") or {"deck_id": deck_id},
                "contract": inspected.get("contract") or {},
                "theme_colors": inspected.get("theme_colors") or {},
                "recipe_1to1": inspected.get("recipe_1to1") or {},
            },
        )
    except (KeyError, FileNotFoundError) as exc:
        _send_json(req, HTTPStatus.NOT_FOUND, {"error": str(exc)})
    except Exception as exc:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": str(exc)})


def _handle_components(req: BaseHTTPRequestHandler, qs: dict[str, list[str]]) -> None:
    try:
        category = _clean_opt_str(qs.get("category", [None])[0])
        mode = _clean_opt_str(qs.get("mode", [None])[0])
        items = list_components(category=category, mode=mode)
        _send_json(req, HTTPStatus.OK, {"components": items, "count": len(items)})
    except Exception as exc:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": str(exc)})


def _handle_component_preview(req: BaseHTTPRequestHandler, body: dict[str, Any]) -> None:
    cid = str(body.get("component_id") or "").strip()
    if not cid:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": "Missing required field: component_id"})
        return
    props = body.get("props")
    if props is None:
        props = {}
    if not isinstance(props, dict):
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": "Field 'props' must be a JSON object"})
        return
    style = str(body.get("style") or "neon_blue").strip() or "neon_blue"
    mode = str(body.get("mode") or "flagship_3d").strip() or "flagship_3d"
    width = max(400, min(2400, int(body.get("width") or 1600)))
    height = max(250, min(1600, int(body.get("height") or 1000)))
    png_bytes = render_visual_component(
        cid,
        props,
        style=style,
        mode=mode,
        size=(width, height),
    )
    _send_bytes(req, HTTPStatus.OK, "image/png", png_bytes)


def _handle_vault_register(req: BaseHTTPRequestHandler, body: dict[str, Any]) -> None:
    fn = _require_fn(req, "register_custom_template")
    if fn is None:
        return
    pptx_path = _materialize_byot_path(body)
    name = _clean_opt_str(body.get("name"), ignore_all=False)
    mode = _clean_opt_str(body.get("mode"), ignore_all=False)
    res = _call_compat(fn, str(pptx_path), name=name, mode=mode)
    if isinstance(res, dict):
        _send_json(req, HTTPStatus.OK, res)
    else:
        _send_json(req, HTTPStatus.OK, {"status": "ok", "template": res})


def _handle_vault_upload(req: BaseHTTPRequestHandler, parsed_qs: dict[str, list[str]]) -> None:
    raw_payload = _read_raw_body(req, _MAX_UPLOAD_BODY_BYTES)
    if raw_payload is None:
        return

    ctype = (req.headers.get("Content-Type") or "").lower()
    is_json = ("application/json" in ctype) or raw_payload.lstrip()[:1] == b"{"

    try:
        if is_json:
            try:
                body = json.loads(raw_payload.decode("utf-8"))
            except Exception as exc:
                raise ValueError(f"Invalid JSON upload payload: {exc}") from exc
            if not isinstance(body, dict):
                raise ValueError("JSON upload payload must be an object")
            filename = str(body.get("filename") or "uploaded_template.pptx").strip() or "uploaded_template.pptx"
            raw_b64 = body.get("data_b64") if body.get("data_b64") is not None else body.get("pptx_base64")
            if not isinstance(raw_b64, str) or not raw_b64.strip():
                raise ValueError("Missing required field: data_b64")
            b64_clean = raw_b64.strip()
            if "," in b64_clean and b64_clean.startswith("data:"):
                b64_clean = b64_clean.split(",", 1)[1]
            try:
                raw_bytes = base64.b64decode(b64_clean, validate=True)
            except Exception as exc:
                raise ValueError(f"Invalid base64 payload: {exc}") from exc
            name = _clean_opt_str(body.get("name"), ignore_all=False)
            mode = _clean_opt_str(body.get("mode"), ignore_all=False)
            color_family = _clean_opt_str(body.get("color_family"), ignore_all=False)
            kb_raw = body.get("keep_branding")
            keep_branding = True if kb_raw is None else bool(kb_raw)
        else:
            hdr_fn = req.headers.get("X-Filename") or parsed_qs.get("filename", [None])[0] or "uploaded_template.pptx"
            filename = unquote(str(hdr_fn)).strip() or "uploaded_template.pptx"
            hdr_name = req.headers.get("X-Template-Name") or parsed_qs.get("name", [None])[0]
            name = _clean_opt_str(unquote(str(hdr_name)), ignore_all=False) if hdr_name else None
            hdr_mode = req.headers.get("X-Mode") or parsed_qs.get("mode", [None])[0]
            mode = _clean_opt_str(unquote(str(hdr_mode)), ignore_all=False) if hdr_mode else None
            hdr_cf = req.headers.get("X-Color-Family") or parsed_qs.get("color_family", [None])[0]
            color_family = _clean_opt_str(unquote(str(hdr_cf)), ignore_all=False) if hdr_cf else None
            hdr_kb = req.headers.get("X-Keep-Branding") or parsed_qs.get("keep_branding", [None])[0]
            kb_parsed = _parse_opt_bool(hdr_kb) if hdr_kb is not None else None
            keep_branding = True if kb_parsed is None else kb_parsed
            raw_bytes = raw_payload

        if len(raw_bytes) < 4 or raw_bytes[:2] != b"PK":
            raise ValueError("Invalid .pptx archive: missing ZIP PK signature")

        reg_fn = _require_fn(req, "register_uploaded_template_bytes")
        if reg_fn is None:
            return
        insp_fn = _require_fn(req, "inspect_template_deck")
        if insp_fn is None:
            return

        reg_res = _call_compat(
            reg_fn,
            filename,
            raw_bytes,
            name=name,
            mode=mode,
            color_family=color_family,
            keep_branding=keep_branding,
        )
        deck = reg_res["deck"] if (isinstance(reg_res, dict) and isinstance(reg_res.get("deck"), dict)) else reg_res
        if not isinstance(deck, dict) or not deck.get("deck_id"):
            raise ValueError("Uploaded template registration did not return deck_id")
        deck_id = str(deck["deck_id"])
        inspected = _call_compat(insp_fn, deck_id, keep_branding=keep_branding)
        if not isinstance(inspected, dict):
            inspected = {}
        _send_json(
            req,
            HTTPStatus.OK,
            {
                "deck": inspected.get("deck") or deck,
                "contract": inspected.get("contract") or {},
                "theme_colors": inspected.get("theme_colors") or {},
                "recipe_1to1": inspected.get("recipe_1to1") or {},
            },
        )
    except ValueError as exc:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": str(exc)})
    except Exception as exc:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": str(exc)})


def _handle_recipe_draft(req: BaseHTTPRequestHandler, body: dict[str, Any]) -> None:
    fn = _require_fn(req, "draft_controllable_recipe")
    if fn is None:
        return
    topic = str(body.get("topic") or "").strip()
    if not topic:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": "Missing required field: topic"})
        return
    mode = _clean_opt_str(body.get("mode"), ignore_all=False) or "flagship_3d"
    style = _clean_opt_str(body.get("style"), ignore_all=False) or "auto"
    scenes = _coerce_str_list(body.get("scenes"))
    chapters = _coerce_str_list(body.get("chapters"))
    anchor_ref = body.get("anchor_ref")
    res = _call_compat(
        fn,
        topic,
        mode=mode,
        style=style,
        scenes=scenes,
        chapters=chapters,
        anchor_ref=anchor_ref,
    )
    if isinstance(res, dict) and "recipe" in res:
        _send_json(req, HTTPStatus.OK, res)
    else:
        _send_json(req, HTTPStatus.OK, {"status": "ok", "recipe": res})


def _compose_to_dir(compose_fn: Any, recipe: dict[str, Any], tmp_dir: Path) -> tuple[Path, Any, dict[str, Any]]:
    out_pptx = tmp_dir / "deck.pptx"
    contract_out = tmp_dir / "contract.json"
    summary = _call_compat(
        compose_fn,
        recipe,
        out_pptx,
        contract_out=contract_out,
    )
    if not out_pptx.is_file() and isinstance(summary, dict) and summary.get("out_pptx"):
        cand = Path(str(summary["out_pptx"]))
        if cand.is_file():
            out_pptx = cand
    if not out_pptx.is_file():
        raise RuntimeError("Composed PPTX file was not produced")
    if contract_out.is_file():
        contract = json.loads(contract_out.read_text(encoding="utf-8"))
    elif isinstance(summary, dict) and isinstance(summary.get("contract"), dict):
        contract = summary["contract"]
    else:
        contract = extract_slot_contract(out_pptx)
    return out_pptx, summary, contract


def _handle_recipe_compose(req: BaseHTTPRequestHandler, body: dict[str, Any]) -> None:
    compose_fn = _require_fn(req, "compose_from_controllable_recipe")
    if compose_fn is None:
        return
    recipe = body.get("recipe")
    if recipe is None and any(k in body for k in ("slides", "sequence", "topic")):
        recipe = body
    if not isinstance(recipe, dict):
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": "Missing or invalid 'recipe' object"})
        return
    download = bool(body.get("download", False))
    with tempfile.TemporaryDirectory(prefix="openppt_studio_compose_") as tmpd:
        out_pptx, summary, contract = _compose_to_dir(compose_fn, recipe, Path(tmpd))
        if download:
            pptx_bytes = out_pptx.read_bytes()
            _send_bytes(
                req,
                HTTPStatus.OK,
                "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                pptx_bytes,
                filename="openppt_composed.pptx",
            )
            return
        _send_json(
            req,
            HTTPStatus.OK,
            {
                "status": "ok",
                "summary": summary,
                "contract": contract,
                "recipe": recipe,
            },
        )


def _handle_recipe_rewrite_export(req: BaseHTTPRequestHandler, body: dict[str, Any]) -> None:
    compose_fn = _require_fn(req, "compose_from_controllable_recipe")
    if compose_fn is None:
        return
    recipe = body.get("recipe")
    rewrite_spec = body.get("rewrite_spec")
    if not isinstance(recipe, dict) or not isinstance(rewrite_spec, dict):
        _send_json(
            req,
            HTTPStatus.BAD_REQUEST,
            {"error": "Both 'recipe' and 'rewrite_spec' objects are required"},
        )
        return
    with tempfile.TemporaryDirectory(prefix="openppt_studio_rewrite_") as tmpd:
        tmp_dir = Path(tmpd)
        composed_pptx, _, contract = _compose_to_dir(compose_fn, recipe, tmp_dir)
        contract_p = tmp_dir / "contract.json"
        contract_p.write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")
        spec = dict(rewrite_spec)
        spec.setdefault("contract", str(contract_p))
        if recipe.get("mode"):
            spec.setdefault("mode", recipe["mode"])
        if recipe.get("style"):
            spec.setdefault("style", recipe["style"])
        if isinstance(recipe.get("font_profile"), dict):
            spec.setdefault("font_profile", recipe["font_profile"])
        spec.setdefault("keep_branding", bool(contract.get("keep_branding", recipe.get("keep_branding"))))
        if spec["keep_branding"]:
            spec.setdefault("scrub_master_watermarks", False)
        final_pptx = tmp_dir / "rewritten.pptx"
        rewrite_deck_in_place(composed_pptx, spec, final_pptx)
        pptx_bytes = final_pptx.read_bytes()
    _send_bytes(
        req,
        HTTPStatus.OK,
        "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        pptx_bytes,
        filename="openppt_rewritten.pptx",
    )


def _rewrite_spec_has_changes(rewrite_spec: Any) -> bool:
    if not isinstance(rewrite_spec, dict):
        return False
    if rewrite_spec.get("sync_groups"):
        return True
    slides = rewrite_spec.get("slides")
    entries = list(slides.values()) if isinstance(slides, dict) else (list(slides) if isinstance(slides, list) else [])
    for entry in entries:
        if not isinstance(entry, dict):
            continue
        for key in ("slots", "charts", "tables", "pics", "hide_slots", "hide_pics"):
            val = entry.get(key)
            if val:
                return True
    return False


def _handle_studio_render_pptx(req: BaseHTTPRequestHandler, body: dict[str, Any]) -> None:
    compose_fn = _require_fn(req, "compose_from_controllable_recipe")
    if compose_fn is None:
        return
    recipe = body.get("recipe")
    if recipe is None and any(k in body for k in ("slides", "sequence", "topic")):
        recipe = body
    if not isinstance(recipe, dict):
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": "Missing or invalid 'recipe' object"})
        return
    rewrite_spec = body.get("rewrite_spec")

    with tempfile.TemporaryDirectory(prefix="openppt_studio_preview_") as tmpd:
        tmp_dir = Path(tmpd)
        composed_pptx, summary, contract = _compose_to_dir(compose_fn, recipe, tmp_dir)
        active_pptx = composed_pptx
        active_contract = contract
        if _rewrite_spec_has_changes(rewrite_spec):
            contract_p = tmp_dir / "contract.json"
            contract_p.write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")
            spec = dict(rewrite_spec)
            spec.setdefault("contract", str(contract_p))
            if recipe.get("mode"):
                spec.setdefault("mode", recipe["mode"])
            if recipe.get("style"):
                spec.setdefault("style", recipe["style"])
            if isinstance(recipe.get("font_profile"), dict):
                spec.setdefault("font_profile", recipe["font_profile"])
            spec.setdefault("autofix", True)
            spec.setdefault("allow_visual_warnings", True)
            kb = bool(contract.get("keep_branding", recipe.get("keep_branding")))
            spec.setdefault("keep_branding", kb)
            if kb:
                spec.setdefault("scrub_master_watermarks", False)
            final_pptx = tmp_dir / "rewritten.pptx"
            rewrite_deck_in_place(composed_pptx, spec, final_pptx)
            active_pptx = final_pptx
            refreshed = extract_slot_contract(final_pptx, slide_scenes=contract.get("slide_scenes"))
            for k in (
                "topic",
                "mode",
                "resolved_style",
                "font_profile",
                "custom_palette",
                "anchor_ref",
                "keep_branding",
                "slide_scenes",
                "recipe_bindings",
            ):
                if k in contract:
                    refreshed[k] = contract[k]
            active_contract = refreshed
        pptx_bytes = active_pptx.read_bytes()

    _sync_session_id = str(body.get("session_id") or "active").strip() or "active"
    if body.get("sync_session", True):
        try:
            from .control.agent_bridge import sync_browser_session

            raw_ov: dict[str, Any] = {}
            if isinstance(rewrite_spec, dict) and isinstance(rewrite_spec.get("slides"), dict):
                for s_k, s_ent in rewrite_spec["slides"].items():
                    if isinstance(s_ent, dict) and isinstance(s_ent.get("slots"), dict):
                        raw_ov[str(s_k)] = dict(s_ent["slots"])
            locked_in = body.get("locked_slots") if isinstance(body.get("locked_slots"), dict) else None
            expected = body.get("expected_revision")
            sync_browser_session(
                _sync_session_id,
                recipe=recipe,
                slot_overrides=raw_ov if raw_ov or expected is not None else None,
                locked_slots=locked_in,
                contract=active_contract,
                pptx_bytes=pptx_bytes,
                actor="studio-render",
                summary=f"渲染 16:9 原生画布 ({int(active_contract.get('slide_count') or 0)} 页)",
                bump_revision=expected is not None,
                expected_revision=expected,
            )
        except Exception as exc:
            if body.get("expected_revision") is not None:
                _send_json(req, HTTPStatus.CONFLICT, {"error": str(exc)})
                return

    _send_json(
        req,
        HTTPStatus.OK,
        {
            "status": "ok",
            "pptx_b64": base64.b64encode(pptx_bytes).decode("ascii"),
            "sha256": hashlib.sha256(pptx_bytes).hexdigest()[:16],
            "slide_count": int(active_contract.get("slide_count") or len(active_contract.get("slides") or [])),
            "contract": active_contract,
            "summary": summary,
        },
    )


def _handle_agent_session_get(req: BaseHTTPRequestHandler, qs: dict[str, list[str]]) -> None:
    from .control.agent_bridge import load_studio_session

    sid = str(qs.get("session_id", ["active"])[0] or "active")
    inc_pptx = _parse_opt_bool(qs.get("include_pptx", [None])[0]) or False
    since_raw = qs.get("since_revision", [None])[0]
    since_rev = int(since_raw) if (since_raw is not None and str(since_raw).lstrip("-").isdigit()) else None
    try:
        payload = load_studio_session(sid, include_pptx=inc_pptx, since_revision=since_rev)
        _send_json(req, HTTPStatus.OK, payload, cache_control="no-store, max-age=0")
    except Exception as exc:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": str(exc)})


def _handle_agent_session_sync(req: BaseHTTPRequestHandler, body: dict[str, Any]) -> None:
    from .control.agent_bridge import sync_browser_session

    sid = str(body.get("session_id") or "active")
    pptx_b64 = body.get("pptx_b64")
    raw_bytes = base64.b64decode(pptx_b64) if isinstance(pptx_b64, str) and pptx_b64.strip() else None
    snap = sync_browser_session(
        sid,
        recipe=body.get("recipe") if isinstance(body.get("recipe"), dict) else None,
        slot_overrides=body.get("slot_overrides") if isinstance(body.get("slot_overrides"), dict) else None,
        locked_slots=body.get("locked_slots") if isinstance(body.get("locked_slots"), dict) else None,
        contract=body.get("contract") if isinstance(body.get("contract"), dict) else None,
        pptx_bytes=raw_bytes,
        actor=str(body.get("actor") or "browser"),
        summary=str(body.get("summary") or "同步画布状态到 Agent 会话"),
        bump_revision=bool(body.get("bump_revision", False)),
    )
    _send_json(req, HTTPStatus.OK, snap)


def _handle_agent_request(req: BaseHTTPRequestHandler, body: dict[str, Any]) -> None:
    from .control.agent_bridge import enqueue_agent_request

    sid = str(body.get("session_id") or "active")
    snap = enqueue_agent_request(
        sid,
        instruction=str(body.get("instruction") or ""),
        selected_slide_idx=int(body.get("selected_slide_idx") or 0),
        focus_target=body.get("focus_target") if isinstance(body.get("focus_target"), dict) else None,
        recipe=body.get("recipe") if isinstance(body.get("recipe"), dict) else None,
        slot_overrides=body.get("slot_overrides") if isinstance(body.get("slot_overrides"), dict) else None,
        locked_slots=body.get("locked_slots") if isinstance(body.get("locked_slots"), dict) else None,
        contract=body.get("contract") if isinstance(body.get("contract"), dict) else None,
        execution_mode=str(body.get("execution_mode") or "mcp_copilot"),
        expected_revision=body.get("expected_revision"),
    )
    _send_json(req, HTTPStatus.OK, snap)


def _handle_agent_complete(req: BaseHTTPRequestHandler, body: dict[str, Any]) -> None:
    from .control.agent_bridge import complete_agent_request

    sid = str(body.get("session_id") or "active")
    snap = complete_agent_request(
        sid,
        str(body.get("request_id") or ""),
        status=str(body.get("status") or "completed"),
        reply=str(body.get("reply") or ""),
        pptx_path=body.get("pptx_path"),
        recipe=body.get("recipe"),
        slot_overrides=body.get("slot_overrides"),
        contract=body.get("contract"),
        actor=str(body.get("actor") or "openppt-agent"),
    )
    _send_json(req, HTTPStatus.OK, snap)


def _handle_studio_ai_tweak(req: BaseHTTPRequestHandler, body: dict[str, Any]) -> None:
    raw_inst = str(body.get("instruction") or "").strip()
    if not raw_inst:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": "Missing required field: instruction"})
        return
    recipe_in = body.get("recipe")
    if not isinstance(recipe_in, dict):
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": "Missing or invalid 'recipe' object"})
        return

    recipe = json.loads(json.dumps(recipe_in, ensure_ascii=False))
    slot_overrides = json.loads(json.dumps(body.get("slot_overrides") or {}, ensure_ascii=False))
    sel_idx = max(0, int(body.get("selected_slide_idx") or 0))
    contract = body.get("contract") if isinstance(body.get("contract"), dict) else None
    low = raw_inst.lower()
    actions: list[str] = []

    if any(k in low for k in ("科研", "学术", "论文", "基金", "scientific")):
        recipe["mode"] = "scientific"
        actions.append("切换为科研学术模式 (scientific)")
    elif any(k in low for k in ("旗舰", "路演", "3d", "flagship")):
        recipe["mode"] = "flagship_3d"
        actions.append("切换为 3D 旗舰路演模式 (flagship_3d)")

    hex_match = re.search(r"#([0-9a-fA-F]{6})\b", raw_inst)
    if hex_match:
        hex_code = "#" + hex_match.group(1).upper()
        recipe["custom_palette"] = {
            "mode": recipe.get("mode") or "flagship_3d",
            "primary": hex_code,
            "accent": hex_code,
            "stage_bg": "#061229" if (recipe.get("mode") != "scientific") else "#FFFFFF",
        }
        actions.append(f"套用自定义主色 {hex_code}")
    else:
        palette_cues: tuple[tuple[tuple[str, ...], str], ...] = (
            (("cobalt_light", "浅色钴蓝", "浅色 saas", "白色软件"), "cobalt_light"),
            (("emerald_fresh", "清新绿", "浅绿生态"), "emerald_fresh"),
            (("warm_consumer", "暖消费", "暖色家居", "宠物暖色"), "warm_consumer"),
            (("emerald_cyber", "emerald", "双碳", "翠绿", "环保绿"), "emerald_cyber"),
            (("cyan_biotech", "cyan", "青蓝", "海洋", "生科青"), "cyan_biotech"),
            (("neon_blue", "赛博蓝", "电光蓝", "深蓝 3d"), "neon_blue"),
            (("violet_cyber", "星际紫", "蓝紫"), "violet_cyber"),
            (("academic_purple", "研紫", "交叉紫"), "academic_purple"),
            (("black_gold", "黑金", "曜石", "暗金"), "black_gold"),
            (("crimson_red", "国赛红", "赤金"), "crimson_red"),
            (("crimson_award", "朱红", "党建红", "获奖红", "红金科研"), "crimson_award"),
            (("teal_lab", "临床青", "青绿"), "teal_lab"),
            (("nsfc_navy", "基金蓝", "科研蓝", "学术深蓝"), "nsfc_navy"),
            (("warm_academic", "琥珀", "暖陶", "暖橙"), "warm_academic"),
            (("slate_minimal", "石墨灰", "极简灰"), "slate_minimal"),
        )
        matched_pal: str | None = None
        for cues, pal_id in palette_cues:
            if any(c in low for c in cues):
                matched_pal = pal_id
                break
        if matched_pal and matched_pal in PALETTES:
            recipe["custom_palette"] = None
            recipe["style"] = matched_pal
            recipe["mode"] = PALETTES[matched_pal].mode
            actions.append(f"切换全套配色为 {matched_pal}")

    slides = list(recipe.get("slides") or [])
    if slides and sel_idx >= len(slides):
        sel_idx = len(slides) - 1

    if slides:
        cur_slide = slides[sel_idx]
        chart_cues: tuple[tuple[tuple[str, ...], str], ...] = (
            (("2d 柱", "二维柱", "平面柱", "column_2d"), "column_2d"),
            (("2d 条", "二维条", "平面条", "bar_2d"), "bar_2d"),
            (("2d 堆叠", "二维堆叠", "stacked_column_2d"), "stacked_column_2d"),
            (("2d 面积", "二维面积", "area_2d"), "area_2d"),
            (("环形图", "甜甜圈", "doughnut_2d", "doughnut"), "doughnut_2d"),
            (("折线", "趋势图", "line_2d", "line_markers"), "line_2d"),
            (("圆柱", "cylinder"), "cylinder_3d"),
            (("棱锥", "圆锥", "cone", "pyramid"), "cone_3d"),
            (("条形", "横向柱", "bar_3d"), "bar_3d"),
            (("百分比堆叠", "percent_stacked"), "percent_stacked_column_3d"),
            (("堆叠", "stacked"), "stacked_column_3d"),
            (("柱状", "棱柱", "column_3d"), "column_3d"),
            (("饼图", "pie"), "pie_3d"),
            (("面积", "area"), "area_3d"),
        )
        picked_ct: str | None = None
        for cues, ct in chart_cues:
            if any(c in low for c in cues):
                picked_ct = ct
                break
        if picked_ct:
            cb = dict(cur_slide.get("component_bindings") or {})
            cb["chart_type"] = picked_ct
            cur_slide["component_bindings"] = cb
            ov = dict(cur_slide.get("chart_override") or {})
            ov["chart_type"] = picked_ct
            cur_slide["chart_override"] = ov
            actions.append(f"第 {sel_idx + 1} 页图表切换为 {picked_ct}")

        if any(k in low for k in ("去掉底座", "关闭底座", "隐藏底座")):
            cb = dict(cur_slide.get("component_bindings") or {})
            cb["show_pedestal"] = False
            cur_slide["component_bindings"] = cb
            ov = dict(cur_slide.get("chart_override") or {})
            ov["show_pedestal"] = False
            cur_slide["chart_override"] = ov
            actions.append("已关闭 3D 舞台底座")
        elif any(k in low for k in ("开启底座", "显示底座", "加上底座")):
            cb = dict(cur_slide.get("component_bindings") or {})
            cb["show_pedestal"] = True
            cur_slide["component_bindings"] = cb
            ov = dict(cur_slide.get("chart_override") or {})
            ov["show_pedestal"] = True
            cur_slide["chart_override"] = ov
            actions.append("已开启 3D 舞台底座")

        search_fn = _resolve_control_fn("search_catalog_slides")
        if search_fn is not None and any(k in low for k in ("加一页", "新增一页", "添加一页", "增加一页", "换版式", "换个版式", "换一页", "替换此页")):
            scene_hint = None
            if any(k in low for k in ("图表", "数据", "市场")):
                scene_hint = "market_charts"
            elif any(k in low for k in ("表格", "对比")):
                scene_hint = "comparison_table"
            elif any(k in low for k in ("架构", "技术")):
                scene_hint = "tech_architecture"
            elif any(k in low for k in ("流程", "工作流")):
                scene_hint = "process_workflow"
            elif any(k in low for k in ("时间轴", "路线", "里程碑")):
                scene_hint = "timeline_roadmap"
            elif any(k in low for k in ("痛点", "背景")):
                scene_hint = "pain_points"
            cands_res = _call_compat(
                search_fn,
                mode=recipe.get("mode") or "flagship_3d",
                scene=scene_hint,
                has_chart=True if "图表" in raw_inst else None,
                has_table=True if "表格" in raw_inst else None,
                limit=10,
            )
            cand_list = list(cands_res.get("slides") if isinstance(cands_res, dict) else (cands_res or []))
            if cand_list:
                if any(k in low for k in ("加一页", "新增一页", "添加一页", "增加一页")):
                    picked = cand_list[0]
                    new_sl = {
                        "out_slide": len(slides) + 1,
                        "target_scene": picked.get("scene") or scene_hint or "general_layout",
                        "slide_ref": picked.get("slide_ref"),
                        "deck_id": picked.get("deck_id"),
                        "deck_name": picked.get("deck_name"),
                        "orig_p": picked.get("page") or picked.get("orig_p") or 1,
                        "hdr": picked.get("summary") or "",
                        "pin": True,
                        "pinned": True,
                    }
                    slides.insert(sel_idx + 1, new_sl)
                    for i, s_item in enumerate(slides):
                        s_item["out_slide"] = i + 1
                    recipe["slides"] = slides
                    actions.append(f"已在第 {sel_idx + 2} 页插入 {new_sl['deck_name']} P{new_sl['orig_p']}")
                else:
                    cur_ref = str(cur_slide.get("slide_ref") or cur_slide.get("ref") or "")
                    picked = next((c for c in cand_list if c.get("slide_ref") != cur_ref), cand_list[0])
                    cur_slide["slide_ref"] = picked.get("slide_ref")
                    cur_slide["ref"] = picked.get("slide_ref")
                    cur_slide["deck_id"] = picked.get("deck_id")
                    cur_slide["deck_name"] = picked.get("deck_name")
                    cur_slide["orig_p"] = picked.get("page") or picked.get("orig_p") or 1
                    cur_slide["hdr"] = picked.get("summary") or ""
                    cur_slide["pin"] = True
                    cur_slide["pinned"] = True
                    actions.append(f"已将第 {sel_idx + 1} 页版式切换为 {cur_slide['deck_name']} P{cur_slide['orig_p']}")

        elif any(k in low for k in ("删除此页", "删掉这页", "移除此页")) and len(slides) > 1:
            slides.pop(sel_idx)
            for i, s_item in enumerate(slides):
                s_item["out_slide"] = i + 1
            recipe["slides"] = slides
            actions.append(f"已移除第 {sel_idx + 1} 页")

        m_title = re.search(r"(?:主标题|标题|subtitle|副标题)\s*(?:改成|改为|设为|替换为|：|:)\s*(.+)$", raw_inst)
        if m_title:
            new_text = _strip_middle_dots(m_title.group(1).strip().strip("\"'“”"))
            want_sub = ("副标题" in raw_inst or "subtitle" in low)
            slide_key = str(sel_idx + 1)
            c_slide = None
            if contract and isinstance(contract.get("slides"), list) and sel_idx < len(contract["slides"]):
                c_slide = contract["slides"][sel_idx]
            target_sid = None
            if isinstance(c_slide, dict):
                slots_list = list(c_slide.get("slots") or [])
                if want_sub:
                    match_s = next((sl for sl in slots_list if "sub" in str(sl.get("role_hint") or "")), None)
                else:
                    match_s = next((sl for sl in slots_list if str(sl.get("role_hint") or "") in ("hero_title", "slide_title", "title")), None)
                if match_s is None and slots_list:
                    match_s = slots_list[min(1, len(slots_list) - 1) if want_sub else 0]
                if match_s:
                    target_sid = str(match_s.get("slot_id") or "")
            if target_sid:
                so = dict(slot_overrides.get(slide_key) or {})
                so[target_sid] = new_text
                slot_overrides[slide_key] = so
                actions.append(f"已更新第 {slide_key} 页槽位 {target_sid} 文本为「{new_text}」")
            elif not want_sub:
                recipe["topic"] = new_text
                actions.append(f"已更新主题为「{new_text}」")

    if any(k in low for k in ("楷体", "行楷", "手写", "书法")):
        fp = dict(recipe.get("font_profile") or {})
        fp["display_ea"] = "演示镇魂行楷"
        recipe["font_profile"] = fp
        recipe["override_fonts"] = True
        actions.append("主视觉字体切换为 演示镇魂行楷")
    elif any(k in low for k in ("宋体", "衬线", "noto serif")):
        fp = dict(recipe.get("font_profile") or {})
        fp["display_ea"] = "Source Han Serif SC Heavy"
        fp["heading_ea"] = "Noto Serif SC Bold"
        recipe["font_profile"] = fp
        recipe["override_fonts"] = True
        actions.append("字体切换为 思源宋体学术衬线搭配")

    if not actions:
        from .control.agent_bridge import enqueue_agent_request

        sid = str(body.get("session_id") or "active")
        exec_mode = str(body.get("execution_mode") or "mcp_copilot")
        queued_snap = enqueue_agent_request(
            sid,
            instruction=raw_inst,
            selected_slide_idx=sel_idx,
            focus_target=body.get("focus_target") if isinstance(body.get("focus_target"), dict) else None,
            recipe=recipe,
            slot_overrides=slot_overrides,
            locked_slots=body.get("locked_slots") if isinstance(body.get("locked_slots"), dict) else None,
            contract=contract,
            execution_mode=exec_mode,
        )
        req_obj = queued_snap.get("request") or {}
        if queued_snap.get("worker_dispatched"):
            msg = f"已免密转交本机 Agent CLI 后台处理 ({req_obj.get('request_id', '')})，完成后画布将自动刷新"
        else:
            msg = f"已写入当前会话 Agent 协同队列 ({req_obj.get('request_id', '')})，无需配置 API Key，在对话 Agent 运行 openppt studio-inbox --session {sid} 或 MCP 工具即可实时回写画布"
        _send_json(
            req,
            HTTPStatus.OK,
            {
                "status": "queued",
                "queued_for_agent": True,
                "request": req_obj,
                "agent_connection": queued_snap.get("agent_connection"),
                "recipe": recipe,
                "slot_overrides": slot_overrides,
                "message": msg,
            },
        )
        return

    msg = " | ".join(actions)
    _send_json(
        req,
        HTTPStatus.OK,
        {
            "status": "ok",
            "queued_for_agent": False,
            "recipe": recipe,
            "slot_overrides": slot_overrides,
            "message": msg,
        },
    )


def _dispatch_studio_get(
    req: BaseHTTPRequestHandler,
    *,
    hot_reload: bool = True,
    prefer_web_dist: bool = False,
) -> None:
    parsed = urlparse(req.path)
    path = parsed.path
    qs = parse_qs(parsed.query, keep_blank_values=False)

    if path in ("/app", "/app/"):
        if _serve_web_dist_file(req, "index.html"):
            return
        _send_bytes(
            req,
            HTTPStatus.OK,
            "text/html; charset=utf-8",
            render_studio_html().encode("utf-8"),
            cache_control="no-store, max-age=0",
        )
    elif path in ("/", "/index.html"):
        if prefer_web_dist and _serve_web_dist_file(req, "index.html"):
            return
        _send_bytes(
            req,
            HTTPStatus.OK,
            "text/html; charset=utf-8",
            render_studio_html().encode("utf-8"),
            cache_control="no-store, max-age=0",
        )
    elif path.startswith("/assets/") or path.endswith(".wasm") or path in ("/favicon.ico",):
        if _serve_web_dist_file(req, path.lstrip("/")):
            return
        _send_json(req, HTTPStatus.NOT_FOUND, {"error": "Asset not found"})
    elif path == "/api/dev/status":
        _send_json(req, HTTPStatus.OK, _get_dev_status_payload(hot_reload=hot_reload), cache_control="no-store, max-age=0")
    elif path == "/api/fonts/manifest":
        _handle_fonts_manifest(req)
    elif path.startswith("/api/fonts/file/"):
        _handle_font_file(req, path.removeprefix("/api/fonts/file/"))
    elif path == "/api/info":
        _handle_info(req)
    elif path == "/api/catalog/decks":
        _handle_catalog_decks(req, qs)
    elif path in ("/api/catalog/cover", "/api/catalog/presentation"):
        _handle_template_asset(req, qs, cover=path.endswith("/cover"))
    elif path == "/api/catalog/slides":
        _handle_catalog_slides(req, qs)
    elif path == "/api/catalog/slide-svg":
        _handle_slide_svg(req, qs)
    elif path == "/api/catalog/fonts":
        payload, _ = _get_catalog_fonts_payload()
        _send_json(req, HTTPStatus.OK, payload)
    elif path == "/api/catalog/palettes":
        _send_json(req, HTTPStatus.OK, _get_catalog_palettes_payload())
    elif path == "/api/vault/inspect":
        _handle_vault_inspect(req, qs)
    elif path == "/api/components":
        _handle_components(req, qs)
    elif path == "/api/agent/session":
        _handle_agent_session_get(req, qs)
    else:
        _send_json(req, HTTPStatus.NOT_FOUND, {"error": "Not found"})


def _dispatch_studio_post(req: BaseHTTPRequestHandler, *, hot_reload: bool = True) -> None:
    del hot_reload
    parsed = urlparse(req.path)
    path = parsed.path
    qs = parse_qs(parsed.query, keep_blank_values=False)

    if path == "/api/vault/upload":
        _handle_vault_upload(req, qs)
        return

    known_posts = {
        "/api/build",
        "/api/export",
        "/api/component/preview",
        "/api/vault/register",
        "/api/recipe/draft",
        "/api/recipe/compose",
        "/api/recipe/rewrite-export",
        "/api/studio/render-pptx",
        "/api/studio/ai-tweak",
        "/api/agent/session/sync",
        "/api/agent/request",
        "/api/agent/complete",
    }
    if path not in known_posts:
        _send_json(req, HTTPStatus.NOT_FOUND, {"error": "Not found"})
        return

    body = _read_json_body(req, _MAX_POST_BODY_BYTES)
    if body is None:
        return

    try:
        if path == "/api/build":
            brief = body.get("brief", body)
            _, report = build_deck(brief)
            _send_json(req, HTTPStatus.OK, {"status": "ok", "report": report})
        elif path == "/api/export":
            brief = body.get("brief", body)
            with tempfile.TemporaryDirectory() as tmpd:
                out_p = Path(tmpd) / "deck.pptx"
                pptx_bytes, _ = build_deck(brief, out_path=out_p)
            _send_bytes(
                req,
                HTTPStatus.OK,
                "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                pptx_bytes,
            )
        elif path == "/api/component/preview":
            _handle_component_preview(req, body)
        elif path == "/api/vault/register":
            _handle_vault_register(req, body)
        elif path == "/api/recipe/draft":
            _handle_recipe_draft(req, body)
        elif path == "/api/recipe/compose":
            _handle_recipe_compose(req, body)
        elif path == "/api/recipe/rewrite-export":
            _handle_recipe_rewrite_export(req, body)
        elif path == "/api/studio/render-pptx":
            _handle_studio_render_pptx(req, body)
        elif path == "/api/studio/ai-tweak":
            _handle_studio_ai_tweak(req, body)
        elif path == "/api/agent/session/sync":
            _handle_agent_session_sync(req, body)
        elif path == "/api/agent/request":
            _handle_agent_request(req, body)
        elif path == "/api/agent/complete":
            _handle_agent_complete(req, body)
    except FileNotFoundError as exc:
        _send_json(req, HTTPStatus.NOT_FOUND, {"error": str(exc)})
    except Exception as exc:
        _send_json(req, HTTPStatus.BAD_REQUEST, {"error": str(exc)})


def create_studio_server(
    host: str = "127.0.0.1",
    port: int = 8788,
    *,
    hot_reload: bool = True,
    prefer_web_dist: bool = False,
) -> ThreadingHTTPServer:
    """Create a loopback-bound OpenPPT Studio HTTP server with optional AST-guarded hot reload."""
    _get_dev_state()

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: object) -> None:
            return

        def do_GET(self) -> None:
            mod = _sync_and_resolve_studio_module(hot_reload)
            mod._dispatch_studio_get(self, hot_reload=hot_reload, prefer_web_dist=prefer_web_dist)

        def do_POST(self) -> None:
            mod = _sync_and_resolve_studio_module(hot_reload)
            mod._dispatch_studio_post(self, hot_reload=hot_reload)

    return ThreadingHTTPServer((host, port), Handler)
