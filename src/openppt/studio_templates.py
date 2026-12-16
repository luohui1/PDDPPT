from __future__ import annotations

from functools import lru_cache
from io import BytesIO
import os
from pathlib import Path
import re
from threading import Lock
from zipfile import BadZipFile, ZipFile, ZIP_DEFLATED

from .control.catalog import resolve_slide_ref
from .scene_bank.cool_bank import _resolve_ms_root
from .vault.connectors import MSCoolVault


def presentation_copy(path: Path, *, keep_branding: bool = False) -> bytes:
    """Generate a clean, editable preview without modifying a cached source."""
    from .privacy.sanitizer import sanitize_pptx_zmap
    with ZipFile(path) as archive:
        parts = {item.filename: archive.read(item) for item in archive.infolist() if not item.is_dir()}
    sanitize_pptx_zmap(parts, keep_branding=keep_branding, scrub_slide_pii=True)
    output = BytesIO()
    with ZipFile(output, "w", compression=ZIP_DEFLATED, compresslevel=2) as archive:
        for part, data in parts.items():
            archive.writestr(part, data)
    return output.getvalue()


def remember_decks(server, rows: list[dict]) -> None:
    # Reuse the trusted result of the listing. Resolving each cover separately
    # would parse both source catalogues for every visible thumbnail.
    paths = {d["deck_id"]: d.get("source_path") for d in rows if d.get("deck_id")}
    if paths:
        server.studio_paths = {**getattr(server, "studio_paths", {}), **paths}


_sheet_locks = [Lock() for _ in range(8)]


def commercial_sheet(deck_id: str) -> tuple[str, bytes] | None:
    # v12 provides a small four-column contact sheet for each registered deck.
    if not re.fullmatch(r"ms_cool:D[0-9]{3}", deck_id):
        return None
    code = deck_id.split(":")[1]
    rel = f"previews/decks/{code}_sheet.jpg"
    root = _resolve_ms_root(None)
    path = root / rel
    with _sheet_locks[int(code[1:]) % len(_sheet_locks)]:
        if not path.is_file():
            if os.environ.get("OPENPPT_OFFLINE", "").strip() == "1":
                return None
            try:
                path = MSCoolVault(cache_dir=root).fetch_file(rel, timeout=15)
            except Exception:
                return None
        if path.stat().st_size > 8_000_000:
            return None
        raw = path.read_bytes()
        return ("image/jpeg", raw) if raw.startswith(b"\xff\xd8\xff") else None


def catalog_deck(deck_id: str, *, download: bool = False) -> dict:
    # Only registered IDs are accepted. Never treat an input path as a deck.
    source, _, key = deck_id.partition(":")
    if source not in {"custom", "hf_sci", "ms_cool"} or not key or any(c in key for c in "/\\:#"):
        raise ValueError("Invalid template ID")
    info = resolve_slide_ref(deck_id, fetch_cloud=download, prefer_capsule=False)
    if info.get("deck_id") != deck_id or info.get("unresolved"):
        raise ValueError("Template not found")
    return info


@lru_cache(maxsize=96)
def embedded_cover(path: Path, modified: int) -> tuple[str, bytes] | None:
    # PowerPoint embeds this preview in the package. Do not fetch a full deck
    # just to populate the grid, or decompress an unbounded member.
    try:
        with ZipFile(path) as archive:
            for entry in archive.infolist():
                if entry.filename.lower() not in {"docprops/thumbnail.jpeg", "docprops/thumbnail.jpg", "docprops/thumbnail.png"}:
                    continue
                if entry.file_size > 1_500_000:
                    continue
                raw = archive.read(entry)
                if raw.startswith(b"\xff\xd8\xff"):
                    return "image/jpeg", raw
                if raw.startswith(b"\x89PNG\r\n\x1a\n"):
                    return "image/png", raw
    except (OSError, BadZipFile, RuntimeError):
        return None
    return None
