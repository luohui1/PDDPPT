"""Safe credential and cache directory resolution without ever printing secrets."""
from __future__ import annotations

import os
from pathlib import Path


def _parse_dotenv(path: Path) -> dict[str, str]:
    parsed: dict[str, str] = {}
    try:
        text = path.read_text(encoding="utf-8")
    except OSError:
        return parsed
    for raw in text.splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, val = line.split("=", 1)
        key = key.strip()
        val = val.strip()
        if len(val) >= 2 and ((val[0] == '"' and val[-1] == '"') or (val[0] == "'" and val[-1] == "'")):
            val = val[1:-1]
        if key:
            parsed[key] = val
    return parsed


def _candidate_roots(start_dir: Path | None = None) -> list[Path]:
    roots: list[Path] = []
    seen: set[Path] = set()
    seeds = [start_dir.resolve() if start_dir else Path.cwd().resolve(), Path(__file__).resolve()]
    for seed in seeds:
        cur = seed if seed.is_dir() else seed.parent
        for _ in range(8):
            if cur not in seen:
                seen.add(cur)
                roots.append(cur)
            if cur.parent == cur:
                break
            cur = cur.parent
    return roots


def load_dotenv_into_env(start_dir: Path | None = None) -> None:
    """Populate missing environment keys from nearest `.env` files upward."""
    for folder in _candidate_roots(start_dir):
        env_file = folder / ".env"
        if env_file.is_file():
            for k, v in _parse_dotenv(env_file).items():
                if k not in os.environ and v:
                    os.environ[k] = v


def get_secret(name: str, start_dir: Path | None = None) -> str | None:
    """Read secret from process environment or nearest `.env` file."""
    val = os.environ.get(name, "").strip()
    if val:
        return val
    load_dotenv_into_env(start_dir)
    val = os.environ.get(name, "").strip()
    return val or None


def get_repo_root(start_dir: Path | None = None) -> Path:
    """Locate the workspace root containing `openppt/` or `.env`."""
    for folder in _candidate_roots(start_dir):
        if (folder / ".env").is_file() or (folder / ".git").exists() or (folder / "openppt").is_dir():
            return folder
    return Path.cwd().resolve()


def get_cache_root(start_dir: Path | None = None) -> Path:
    """Return local gitignored cache directory for remote template vaults."""
    load_dotenv_into_env(start_dir)
    override = os.environ.get("OPENPPT_CACHE_DIR", "").strip()
    if override:
        p = Path(override)
        if not p.is_absolute():
            p = (get_repo_root(start_dir) / p).resolve()
        p.mkdir(parents=True, exist_ok=True)
        return p
    if start_dir is None:
        for folder in _candidate_roots(None):
            cand = folder / ".cache" / "openppt"
            if cand.is_dir() and any(cand.iterdir()):
                return cand
        pkg_root = Path(__file__).resolve().parents[3]
        base_root = pkg_root if (pkg_root / "pyproject.toml").is_file() else Path.home()
        cache_dir = base_root / ".cache" / "openppt"
        cache_dir.mkdir(parents=True, exist_ok=True)
        return cache_dir
    root = get_repo_root(start_dir)
    cache_dir = root / ".cache" / "openppt"
    cache_dir.mkdir(parents=True, exist_ok=True)
    return cache_dir
