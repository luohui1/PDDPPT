"""Test session defaults and real-cache isolation.

Template rotation memory is off, so live planning picks by topic alone and stays repeatable.

Cache-backed tests keep reading templates and banks from the real cache (``OPENPPT_CACHE_DIR`` is deliberately not
overridden: those tests would silently skip), but no test may write derived state into it. For paths that resolve
inside the real cache root only, the autouse fixture below redirects:

- the chapter-page geometry store (``record_template_geometry``, ``record_broken_template``, ``apply_chapter_geometry``)
  to a per-test copy, seeded from the real store on first use so planners still see the measured verdicts;
- the template usage memory (``recent_template_usage.json``) to a per-test file that starts empty;
- the scientific bank index (``hf_scientific/scientific_slide_bank.json``) to a session shadow: a branch whose bank
  version differs from the cached index rescans once per session and keeps the result there instead of rewriting
  the shared index.

Paths a test passes itself (``cache_root=tmp_path``) are left alone. Template downloads are not redirected.
"""
from __future__ import annotations

import os
from pathlib import Path
import shutil
from typing import Any

import pytest

os.environ.setdefault("OPENPPT_USAGE_FILE", "off")


def _resolve_real_cache_root() -> Path | None:
    """The cache root production code resolves, without leaking ``.env`` keys into the test session."""
    before = set(os.environ)
    try:
        from openppt.vault.credentials import get_cache_root

        return get_cache_root().resolve()
    except Exception:
        return None
    finally:
        for key in set(os.environ) - before:
            os.environ.pop(key, None)


def _inside(path: Any, root: Path | None) -> bool:
    if path is None or root is None:
        return False
    try:
        return Path(os.fspath(path)).resolve().is_relative_to(root)
    except (OSError, TypeError, ValueError):
        return False


class _ShadowedPath(type(Path())):
    """A path inside the real cache whose writes land in the session shadow; reads see the shadow once it exists.

    Only the file calls the scientific bank index uses are shadowed (``write_text`` / ``write_bytes`` / ``read_text``
    / ``read_bytes`` / ``is_file`` / ``exists``); templates, globbing and ``open()`` stay on the real path.
    """

    real_root: Path | None = None
    shadow_root: Path | None = None

    def _shadow(self) -> Path | None:
        real, shadow = _ShadowedPath.real_root, _ShadowedPath.shadow_root
        if real is None or shadow is None:
            return None
        try:
            return shadow / Path(os.fspath(self)).resolve().relative_to(real)
        except (OSError, ValueError):
            return None

    def _read_side(self) -> Path:
        target = self._shadow()
        return target if target is not None and target.is_file() else Path(os.fspath(self))

    def write_text(
        self, data: str, encoding: str | None = None, errors: str | None = None, newline: str | None = None
    ) -> int:
        target = self._shadow()
        if target is None:
            return super().write_text(data, encoding=encoding, errors=errors, newline=newline)
        target.parent.mkdir(parents=True, exist_ok=True)
        return target.write_text(data, encoding=encoding, errors=errors, newline=newline)

    def write_bytes(self, data: bytes) -> int:
        target = self._shadow()
        if target is None:
            return super().write_bytes(data)
        target.parent.mkdir(parents=True, exist_ok=True)
        return target.write_bytes(data)

    def read_text(self, encoding: str | None = None, errors: str | None = None) -> str:
        return self._read_side().read_text(encoding=encoding, errors=errors)

    def read_bytes(self) -> bytes:
        return self._read_side().read_bytes()

    def is_file(self) -> bool:
        target = self._shadow()
        return (target is not None and target.is_file()) or Path(os.fspath(self)).is_file()

    def exists(self, *args: Any, **kwargs: Any) -> bool:
        target = self._shadow()
        return (target is not None and target.exists()) or Path(os.fspath(self)).exists(*args, **kwargs)


@pytest.fixture(scope="session")
def _real_cache_root(tmp_path_factory: pytest.TempPathFactory) -> Any:
    """Resolve the real cache once and give the session shadow for the scientific bank index a home."""
    import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)

    root = _resolve_real_cache_root()
    _ShadowedPath.real_root = root
    _ShadowedPath.shadow_root = tmp_path_factory.mktemp("real_cache_session_shadow")
    yield root
    _ShadowedPath.real_root = _ShadowedPath.shadow_root = None


@pytest.fixture(autouse=True)
def _isolate_real_cache_writes(
    monkeypatch: pytest.MonkeyPatch, tmp_path_factory: pytest.TempPathFactory, _real_cache_root: Path | None
) -> None:
    """Redirect every real-cache writer a test can reach (see the module docstring)."""
    real_root = _real_cache_root
    if real_root is None:
        return
    from openppt.scene_bank import diversity, scene_validator, scientific_bank

    shadows: dict[str, Path] = {}
    test_dir: list[Path] = []

    def per_test_copy(real_path: Path, *, seed: bool) -> Path:
        resolved = Path(os.fspath(real_path)).resolve()
        key = os.path.normcase(str(resolved))
        hit = shadows.get(key)
        if hit is None:
            if not test_dir:
                test_dir.append(tmp_path_factory.mktemp("real_cache_shadow"))
            hit = test_dir[0] / resolved.relative_to(real_root)
            hit.parent.mkdir(parents=True, exist_ok=True)
            if seed and resolved.is_file():
                shutil.copyfile(resolved, hit)
            shadows[key] = hit
        return hit

    orig_geometry = scene_validator._geometry_store_path
    orig_usage = diversity._usage_file
    orig_hf_root = scientific_bank._resolve_hf_root

    def geometry_store_path(cache_root: Path | None = None) -> Path | None:
        path = orig_geometry(cache_root)
        return per_test_copy(path, seed=True) if _inside(path, real_root) else path

    def usage_file(cache_dir: Path | None = None) -> Path:
        path = orig_usage(cache_dir)
        return per_test_copy(path, seed=False) if _inside(path, real_root) else path

    def resolve_hf_root(cache_dir: Path | None) -> Path:
        root = orig_hf_root(cache_dir)
        return _ShadowedPath(root) if _inside(root, real_root) else root

    monkeypatch.setattr(scene_validator, "_geometry_store_path", geometry_store_path)
    monkeypatch.setattr(diversity, "_usage_file", usage_file)
    monkeypatch.setattr(scientific_bank, "_resolve_hf_root", resolve_hf_root)
