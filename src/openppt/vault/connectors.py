"""Remote and local PPTX template vault connectors."""
from __future__ import annotations

from collections.abc import Callable
import hashlib
import http.client
import json
import os
from pathlib import Path
import shutil
import ssl
import sys
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile

from PIL import ImageFont

from ..errors import VaultError
from .credentials import get_cache_root, get_secret


def compute_sha256(path: Path) -> str:
    """Compute lowercase SHA-256 hex digest of a file in 1 MB chunks."""
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        while chunk := fh.read(1024 * 1024):
            h.update(chunk)
    return h.hexdigest()


def _safe_rel_path(rel_path: str) -> Path:
    parts = [p for p in rel_path.replace("\\", "/").split("/") if p]
    if not parts or any(p in (".", "..") or ":" in p for p in parts):
        raise VaultError("UNSAFE_VAULT_PATH", f"Refusing unsafe relative path: {rel_path}")
    return Path(*parts)


def _is_modelscope_url(url: str) -> bool:
    host = (urllib.parse.urlparse(url).hostname or "").lower()
    return host == "modelscope.cn" or host.endswith(".modelscope.cn")


def _json_file_ok(path: Path) -> bool:
    try:
        json.loads(path.read_text(encoding="utf-8"))
        return True
    except (OSError, ValueError):  # JSONDecodeError and UnicodeDecodeError are ValueErrors
        return False


def _starts_like_zip(path: Path) -> bool:
    try:
        with open(path, "rb") as fh:
            return fh.read(4) == b"PK\x03\x04"
    except OSError:
        return False


def _parse_content_range(value: str | None) -> tuple[int, int, int | None] | None:
    """Parse ``bytes start-end/total`` -> (start, end, total|None)."""
    import re

    m = re.match(r"^\s*bytes\s+(\d+)-(\d+)/(\d+|\*)\s*$", value or "", re.I)
    if not m:
        return None
    total = None if m.group(3) == "*" else int(m.group(3))
    return int(m.group(1)), int(m.group(2)), total


_DEFAULT_DOWNLOAD_DEADLINE_S = 300.0
_PROGRESS_EVERY_S = 10.0


class _DownloadDeadline(Exception):
    """The whole download (all mirrors, retries and reads) ran past its total deadline."""


class _MirrorStall(Exception):
    """The current mirror crawls below ``_STALL_BPS``: move to the next one."""


def download_deadline_s(override: float | None = None) -> float:
    """Total seconds one file may take across mirrors, retries and reads (env ``OPENPPT_DOWNLOAD_DEADLINE``)."""
    if override is not None and float(override) > 0:
        return float(override)
    raw = (os.environ.get("OPENPPT_DOWNLOAD_DEADLINE") or "").strip()
    try:
        val = float(raw) if raw else _DEFAULT_DOWNLOAD_DEADLINE_S
    except ValueError:
        val = _DEFAULT_DOWNLOAD_DEADLINE_S
    return val if val > 0 else _DEFAULT_DOWNLOAD_DEADLINE_S


def _mb(n: int | float) -> str:
    return f"{float(n) / 1048576.0:.1f}"


def _progress_line(name: str, have: int, total: int | None, elapsed: float) -> str:
    if total:
        pct = min(100, int(have * 100 / max(1, total)))
        return f"openppt: 下载 {name}：{_mb(have)}/{_mb(total)} MB（{pct}%），已用 {int(elapsed)} 秒"
    return f"openppt: 下载 {name}：{_mb(have)} MB，已用 {int(elapsed)} 秒"


def _deadline_error(name: str, deadline: float, have: int, total: int | None) -> VaultError:
    got = f"{_mb(have)}/{_mb(total)} MB" if total else f"{_mb(have)} MB"
    return VaultError(
        "VAULT_DOWNLOAD_DEADLINE",
        f"下载 {name} 超过总时限 {int(deadline)} 秒（已下载 {got}）。已下载的部分保存在缓存里，"
        f"重新运行同一条命令会从断点续传；网络慢时先设环境变量 OPENPPT_DOWNLOAD_DEADLINE=900 再运行。",
        file=name, deadline_s=deadline, bytes_done=have, bytes_total=total,
    )


# ---------------------------------------------------------------------------------------- mirror choice / speed
# Measured here (2026-12): through the local proxy huggingface.co gave 47 KB/s, hf-mirror.com 262 KB/s and the
# ModelScope CDN 6.5 MB/s for the same deck; the ModelScope ``repo/files`` API ignores Range (200, whole file). So
# a large file probes every mirror with a small ranged request first and downloads from the fastest (several ranged
# chunks in parallel when the server honours Range), falling back to the next on a stall. The ranking is reused for
# small files for an hour (``mirror_rank.json`` in the cache).
_PROBE_BYTES = 262144
_PROBE_TIMEOUT_S = 12.0
_PROBE_GRACE_S = 3.0
_PROBE_SUFFIXES = (".pptx", ".zip", ".potx")
_PARALLEL_MIN_BYTES = 1048576
_PARALLEL_CHUNKS = 4
_RANK_TTL_S = 3600.0
_ANNOUNCE_MIN_S = 20.0
_STALL_BPS = 20 * 1024  # below this for _STALL_WINDOW_S the stream moves to the next mirror
_STALL_WINDOW_S = 20.0
_MANIFEST_META: dict[tuple[str, int], dict[str, tuple[str | None, int | None]]] = {}
_MIRROR_RANK: dict[str, tuple[float, dict[str, float]]] = {}  # rank dir -> (time, mirror key -> score)


def _mirror_key(url: str) -> str:
    """'ms-resolve' / 'ms-api' / host: URLs of one mirror share a speed."""
    host = (urllib.parse.urlparse(url).hostname or "").lower()
    if _is_modelscope_url(url):
        return "ms-api" if "/api/" in url else "ms-resolve"
    return host or url


def _load_rank(rank_dir: Path | None) -> dict[str, float]:
    """The mirror ranking measured in the last hour for a vault cache (``<vault cache>/mirror_rank.json``)."""
    key = str(rank_dir or "")
    hit = _MIRROR_RANK.get(key)
    if hit and time.time() - hit[0] < _RANK_TTL_S:
        return hit[1]
    if rank_dir is None:
        return {}
    try:
        f = rank_dir / "mirror_rank.json"
        if f.is_file():
            d = json.loads(f.read_text(encoding="utf-8"))
            if time.time() - float(d.get("ts") or 0) < _RANK_TTL_S and isinstance(d.get("bps"), dict):
                got = {str(k): float(v) for k, v in d["bps"].items()}
                _MIRROR_RANK[key] = (float(d["ts"]), got)
                return got
    except (OSError, ValueError, TypeError):
        pass
    return {}


def _save_rank(rank_dir: Path | None, bps: dict[str, float]) -> None:
    ts = time.time()
    _MIRROR_RANK[str(rank_dir or "")] = (ts, dict(bps))
    if rank_dir is None:
        return
    try:
        f = rank_dir / "mirror_rank.json"
        tmp = f.with_name(f".{f.name}.{os.getpid()}.tmp")
        tmp.write_text(json.dumps({"ts": ts, "bps": dict(bps)}), encoding="utf-8")
        os.replace(tmp, f)
    except OSError:
        pass


def _order_by_rank(urls: list[str], rank: dict[str, float]) -> list[str]:
    if not rank:
        return list(urls)
    pos = {u: i for i, u in enumerate(urls)}
    return sorted(urls, key=lambda u: (-(rank.get(_mirror_key(u), -1.0)), pos[u]))


def _probe_one(url: str, hdrs: dict[str, str]) -> dict:
    """One small ranged GET: bytes/s, whether Range is honoured, the full size."""
    t0 = time.monotonic()
    out = {"url": url, "bps": 0.0, "ttfb": _PROBE_TIMEOUT_S, "range_ok": False, "total": None, "ok": False, "headers": hdrs}
    try:
        req = urllib.request.Request(
            url, headers={"User-Agent": "openppt/0.3", **(hdrs or {}), "Range": f"bytes=0-{_PROBE_BYTES - 1}"},
        )
        with urllib.request.urlopen(req, timeout=_PROBE_TIMEOUT_S) as resp:
            status = getattr(resp, "status", 200) or 200
            crange = _parse_content_range(resp.headers.get("Content-Range")) if status == 206 else None
            n = n_first = 0
            t_first = None
            while n < _PROBE_BYTES:
                chunk = resp.read(min(16384, _PROBE_BYTES - n))
                if not chunk:
                    break
                if t_first is None:
                    t_first, n_first = time.monotonic(), len(chunk)
                n += len(chunk)
                if time.monotonic() - t0 > _PROBE_TIMEOUT_S:
                    break
        t_end = time.monotonic()
        # Stream speed after the first byte: a slow handshake (redirects, TLS) is paid once, the speed every byte.
        if t_first is not None and n > n_first and t_end - t_first > 0.02:
            bps = (n - n_first) / (t_end - t_first)
        else:
            bps = n / max(1e-3, t_end - t0)
        out.update(
            ok=n > 0, bps=bps, ttfb=(t_first or t_end) - t0,
            range_ok=crange is not None and crange[0] == 0, total=crange[2] if crange else None,
        )
        if status == 200 and n > 0:
            cl = resp.headers.get("Content-Length")
            out["total"] = int(cl) if cl and cl.isdigit() else None
    except Exception:  # noqa: BLE001 - a mirror that fails the probe goes last
        pass
    return out


def _probe_mirrors(
    urls: list[str], header_candidates: list[dict[str, str]] | Callable[[str], list[dict[str, str]]],
) -> list[dict]:
    """Probe every mirror at once; fastest first, failed ones last. Waits at most ``_PROBE_TIMEOUT_S``, and only
    ``_PROBE_GRACE_S`` more once one mirror answered (a mirror slower than that is no candidate anyway)."""
    import threading  # noqa: PLC0415

    jobs = []
    for u in urls:
        hc = (header_candidates(u) if callable(header_candidates) else header_candidates) or [{}]
        jobs.append((u, hc[0] or {}))
    slots: list[dict | None] = [None] * len(jobs)

    def _run(i: int) -> None:
        slots[i] = _probe_one(*jobs[i])

    threads = [threading.Thread(target=_run, args=(i,), daemon=True) for i in range(len(jobs))]
    for th in threads:
        th.start()
    t0, first_ok = time.monotonic(), None
    while time.monotonic() - t0 < _PROBE_TIMEOUT_S + 1.0:
        if all(s is not None for s in slots):
            break
        if first_ok is None and any(s is not None and s["ok"] for s in slots):
            first_ok = time.monotonic()
        if first_ok is not None and time.monotonic() - first_ok >= _PROBE_GRACE_S:
            break
        time.sleep(0.05)
    res = [
        s if s is not None else {"url": jobs[i][0], "bps": 0.0, "ttfb": _PROBE_TIMEOUT_S, "range_ok": False,
                                 "total": None, "ok": False, "headers": jobs[i][1]}
        for i, s in enumerate(list(slots))
    ]
    size = next((r["total"] for r in res if r.get("total")), None) or 40 * 1048576

    def _eta(r: dict) -> float:
        # a mirror honouring Range downloads in parallel pieces (about twice as fast through a throttled proxy)
        return r["ttfb"] + size / max(1.0, r["bps"] * (2.0 if r["range_ok"] else 1.0))

    for r in res:
        r["eta"] = _eta(r) if r["ok"] else float("inf")
    return sorted(res, key=lambda r: (not r["ok"], r["eta"]))


class _DownloadLock:
    """One process at a time downloads a given cache file (a shared cache used to throw PermissionError on the
    ``.part`` file and, with two writers appending, produced a corrupt deck). Others wait for it and reuse the
    result; a lock left by a dead process or older than the deadline is taken over."""

    def __init__(self, dest: Path, wait_s: float) -> None:
        self.path = dest.parent / f".{dest.name}.lock"
        self.wait_s = max(5.0, float(wait_s))
        self.held = False
        self.waited = False

    @staticmethod
    def _alive(pid: int) -> bool:
        if pid <= 0:
            return False
        if pid == os.getpid():
            return True
        try:
            if os.name == "nt":
                import ctypes  # noqa: PLC0415

                h = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
                if not h:
                    return False
                code = ctypes.c_ulong()
                ctypes.windll.kernel32.GetExitCodeProcess(h, ctypes.byref(code))
                ctypes.windll.kernel32.CloseHandle(h)
                return code.value == 259  # STILL_ACTIVE
            os.kill(pid, 0)
            return True
        except Exception:  # noqa: BLE001
            return False

    def __enter__(self) -> "_DownloadLock":
        t0 = time.monotonic()
        announced = False
        while True:
            try:
                fd = os.open(str(self.path), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                with os.fdopen(fd, "w") as fh:
                    fh.write(f"{os.getpid()} {time.time():.0f}")
                self.held = True
                return self
            except FileExistsError:
                pass
            except OSError:
                return self  # no lock possible here (read-only dir...): download unlocked as before
            try:
                pid_s, ts_s = (self.path.read_text(encoding="utf-8").split() + ["0", "0"])[:2]
                pid, ts = int(pid_s), float(ts_s)
            except (OSError, ValueError):
                pid, ts = 0, 0.0
            if not self._alive(pid) or time.time() - ts > self.wait_s + 120.0:
                try:
                    self.path.unlink()
                except OSError:
                    pass
                continue
            self.waited = True
            if not announced:
                print(f"openppt: 另一个进程正在下载 {self.path.name[1:-5]}，等它下完直接用", file=sys.stderr, flush=True)
                announced = True
            if time.monotonic() - t0 > self.wait_s:
                return self  # waited long enough: download on our own (own .part name, see the caller)
            time.sleep(1.0)
            if self.path.with_name(self.path.name[1:-5]).is_file() and not self.path.exists():
                continue

    def __exit__(self, *exc: object) -> None:
        if self.held:
            try:
                self.path.unlink()
            except OSError:
                pass


def _dest_ok(dest: Path, expected_sha256: str | None, expected_size: int | None) -> bool:
    if not (dest.is_file() and dest.stat().st_size > 0):
        return False
    if dest.suffix.lower() in (".pptx", ".zip") and not zipfile.is_zipfile(dest):
        return False
    if dest.suffix.lower() == ".json" and not _json_file_ok(dest):
        return False
    if expected_size is not None and dest.stat().st_size != int(expected_size):
        return False
    return not expected_sha256 or compute_sha256(dest).lower() == expected_sha256.lower()


def _parallel_ranged(
    url: str, hdrs: dict[str, str], dest: Path, part_path: Path, total: int, *, deadline: float, t_start: float,
    progress: dict, timeout: float,
) -> bool:
    """Fetch ``total`` bytes as ``_PARALLEL_CHUNKS`` ranged pieces at once into ``<part>.<i>of<n>`` files (each
    resumable), then join them into ``part_path``. True when every piece arrived whole."""
    from concurrent.futures import ThreadPoolExecutor  # noqa: PLC0415

    n = _PARALLEL_CHUNKS
    size = -(-total // n)
    spans = [(i, i * size, min(total, (i + 1) * size) - 1) for i in range(n) if i * size < total]
    pieces = {i: part_path.with_name(f"{part_path.name}.{i}of{n}") for i, _a, _b in spans}
    done_bytes = {i: (pieces[i].stat().st_size if pieces[i].is_file() else 0) for i, _a, _b in spans}
    failed: list[int] = []

    def _left() -> float:
        return deadline - (time.monotonic() - t_start)

    def _one(span: tuple[int, int, int]) -> None:
        i, a, b = span
        want = b - a + 1
        for _attempt in range(3):
            have = pieces[i].stat().st_size if pieces[i].is_file() else 0
            if have >= want:
                return
            if _left() <= 0:
                break
            req = urllib.request.Request(
                url, headers={"User-Agent": "openppt/0.3", **(hdrs or {}), "Range": f"bytes={a + have}-{b}"},
            )
            try:
                with urllib.request.urlopen(req, timeout=max(1.0, min(timeout, _left()))) as resp:
                    crange = _parse_content_range(resp.headers.get("Content-Range"))
                    if (getattr(resp, "status", 200) or 200) != 206 or crange is None or crange[0] != a + have:
                        break  # Range not honoured for this piece: the single stream takes over
                    with open(pieces[i], "ab") as fh:
                        while True:
                            chunk = resp.read(65536)
                            if not chunk:
                                break
                            fh.write(chunk)
                            done_bytes[i] += len(chunk)
                            if time.monotonic() - t_start > deadline:
                                return
            except (urllib.error.URLError, http.client.HTTPException, ssl.SSLError, TimeoutError, OSError):
                continue
        if (pieces[i].stat().st_size if pieces[i].is_file() else 0) < want:
            failed.append(i)

    with ThreadPoolExecutor(max_workers=len(spans)) as ex:
        futs = [ex.submit(_one, s) for s in spans]
        while not all(f.done() for f in futs):
            time.sleep(0.5)
            progress["have"] = sum(done_bytes.values())
            now = time.monotonic()
            if now - progress["last"] >= _PROGRESS_EVERY_S:
                progress["last"] = now
                print(_progress_line(dest.name, progress["have"], total, now - t_start), file=sys.stderr, flush=True)
    if failed or any((pieces[i].stat().st_size if pieces[i].is_file() else 0) != b - a + 1 for i, a, b in spans):
        if time.monotonic() - t_start > deadline:
            raise _DownloadDeadline()
        return False
    with open(part_path, "wb") as out:
        for i, _a, _b in spans:
            with open(pieces[i], "rb") as fh:
                shutil.copyfileobj(fh, out, length=1048576)
    for p in pieces.values():
        p.unlink(missing_ok=True)
    return True


def _atomic_download_candidates(
    urls: list[str],
    dest: Path,
    header_candidates: list[dict[str, str]] | Callable[[str], list[dict[str, str]]],
    timeout: int = 90,
    *,
    expected_sha256: str | None = None,
    expected_size: int | None = None,
    retries: int = 4,
    deadline_s: float | None = None,
    approx_size: int | None = None,
    manifest_sha256: str | None = None,
    rank_dir: Path | None = None,
) -> Path:
    """Download the first URL that works into ``dest`` (atomic, Range-resumable).

    ``timeout`` bounds each connect / read; ``deadline_s`` (default `download_deadline_s()`) bounds the whole download
    across mirrors, retries and reads: a trickling connection that never trips the read timeout stops at the deadline
    with ``VAULT_DOWNLOAD_DEADLINE`` (the ``.part`` file is kept, so a rerun resumes). Progress goes to stderr every
    ``_PROGRESS_EVERY_S`` seconds once a download takes that long.

    One process downloads a file at a time (`_DownloadLock`); a large archive with several mirrors probes them first
    and goes to the fastest, in parallel ranged pieces when the server honours Range; the expected size and time are
    printed before a long download; a finished or resumed file is checked against ``expected_sha256`` (a mismatch
    deletes it and downloads again from zero).
    """
    deadline = download_deadline_s(deadline_s)
    t_start = time.monotonic()
    progress = {"last": t_start, "have": 0, "total": expected_size}
    if _dest_ok(dest, expected_sha256, expected_size) and (
        expected_sha256 is not None or _archive_intact(dest, manifest_sha256)
    ):
        return dest
    if dest.is_file() and expected_sha256 is None and dest.suffix.lower() in (".pptx", ".zip"):
        print(f"openppt: 缓存里的 {dest.name} 已损坏（压缩包成员读不出），重新下载", file=sys.stderr, flush=True)
        dest.unlink(missing_ok=True)
    dest.parent.mkdir(parents=True, exist_ok=True)
    try:
        with _DownloadLock(dest, deadline) as lock:
            if lock.waited and _dest_ok(dest, expected_sha256, expected_size):
                return dest
            part_path = dest.parent / f".{dest.name}.part"
            if not lock.held and lock.waited:
                part_path = dest.parent / f".{dest.name}.{os.getpid()}.part"  # never share a writer's .part
            known = _load_rank(rank_dir)
            ranked = _order_by_rank(urls, known)
            probe: dict | None = None
            http_urls = [u for u in ranked if u.startswith(("http://", "https://"))]
            # large archives always probe; for a vault any other file probes once when no fresh ranking exists
            # (templates suggest fetches a dozen previews: they then all come from the fastest mirror)
            if len(http_urls) >= 2 and (
                dest.suffix.lower() in _PROBE_SUFFIXES
                or (rank_dir is not None and not any(_mirror_key(u) in known for u in http_urls))
            ):
                results = _probe_mirrors(http_urls, header_candidates)
                rank = dict(known)
                for r in results:  # higher = sooner done (1e6 / expected seconds for a large file)
                    rank[_mirror_key(r["url"])] = round(1e6 / r["eta"], 3) if r["ok"] and r["eta"] > 0 else 0.0
                _save_rank(rank_dir, rank)
                ranked = _order_by_rank(urls, rank)
                probe = next((r for r in results if r["ok"]), None)
            total = (probe or {}).get("total") or expected_size or approx_size
            if probe and total and probe["bps"] > 0:
                eta = probe["ttfb"] + total / max(1.0, probe["bps"] * (2.0 if probe["range_ok"] else 1.0))
                if eta >= _ANNOUNCE_MIN_S or total >= 20 * 1048576:
                    print(
                        f"openppt: 要下载 {dest.name}（{_mb(total)} MB），测得 {_mirror_key(probe['url'])} 最快"
                        f"（{probe['bps'] / 1024:.0f} KB/s），预计约 {int(eta) + 1} 秒"
                        + (f"，超过下载时限 {int(deadline)} 秒，可先设 OPENPPT_DOWNLOAD_DEADLINE" if eta > deadline else ""),
                        file=sys.stderr, flush=True,
                    )
            if (
                probe and probe["range_ok"] and probe["total"] and probe["total"] >= _PARALLEL_MIN_BYTES
                and not (part_path.is_file() and part_path.stat().st_size > 0)
            ):
                progress["total"] = probe["total"]
                try:
                    joined = _parallel_ranged(
                        probe["url"], probe["headers"], dest, part_path, int(probe["total"]),
                        deadline=deadline, t_start=t_start, progress=progress, timeout=float(timeout),
                    )
                except _DownloadDeadline:
                    raise
                except Exception:  # noqa: BLE001 - the single stream below takes over
                    joined = False
                if joined:
                    bad = (
                        (expected_size is not None and part_path.stat().st_size != int(expected_size))
                        or (expected_sha256 and compute_sha256(part_path).lower() != expected_sha256.lower())
                        or (dest.suffix.lower() in (".pptx", ".zip") and not zipfile.is_zipfile(part_path))
                    )
                    if not bad:
                        _replace_into(part_path, dest)
                        return dest
                    part_path.unlink(missing_ok=True)  # pieces joined to a wrong file: start over below
            out = _atomic_download_candidates_inner(
                ranked, dest, header_candidates, timeout,
                expected_sha256=expected_sha256, expected_size=expected_size, retries=retries,
                deadline=deadline, t_start=t_start, progress=progress, part_path=part_path,
            )
            if expected_sha256 is None and not _archive_intact(out, manifest_sha256):
                # A resumed archive whose central directory reads fine can still hold a broken member (D063:
                # 'invalid stored block lengths'): test every member and download again from zero.
                print(f"openppt: {dest.name} 下载后校验不过（压缩包成员损坏），从头重新下载", file=sys.stderr, flush=True)
                out.unlink(missing_ok=True)
                part_path.unlink(missing_ok=True)
                out = _atomic_download_candidates_inner(
                    ranked, dest, header_candidates, timeout,
                    expected_sha256=None, expected_size=expected_size, retries=retries,
                    deadline=deadline, t_start=t_start, progress=progress, part_path=part_path,
                )
                if not _archive_intact(out, manifest_sha256):
                    out.unlink(missing_ok=True)
                    raise VaultError("VAULT_CORRUPT_ZIP", f"Downloaded archive is corrupt twice: {dest.name}")
            return out
    except _DownloadDeadline:
        raise _deadline_error(dest.name, deadline, int(progress["have"]), progress["total"]) from None


def _zip_members_ok(path: Path) -> bool:
    try:
        with zipfile.ZipFile(path) as zf:
            return zf.testzip() is None
    except Exception:  # noqa: BLE001
        return False


def _archive_intact(path: Path, manifest_sha256: str | None = None) -> bool:
    """A .pptx / .zip whose hash is the manifest's, or whose every member decompresses (checked once per file
    version: a ``.<name>.ok`` marker holds size and mtime). Other files: True."""
    if path.suffix.lower() not in (".pptx", ".zip"):
        return True
    try:
        st = path.stat()
    except OSError:
        return False
    stamp = f"{st.st_size} {st.st_mtime_ns}"
    marker = path.with_name(f".{path.name}.ok")
    try:
        if marker.is_file() and marker.read_text(encoding="utf-8").strip() == stamp:
            return True
    except OSError:
        pass
    ok = bool(manifest_sha256) and compute_sha256(path).lower() == str(manifest_sha256).lower()
    ok = ok or _zip_members_ok(path)
    if ok:
        try:
            marker.write_text(stamp, encoding="utf-8")
        except OSError:
            pass
    return ok


def _replace_into(src: Path, dest: Path) -> None:
    """Atomic rename; another process holding ``dest`` open (Windows) gets a few short retries."""
    for i in range(6):
        try:
            os.replace(src, dest)
            return
        except PermissionError:
            if dest.is_file() and dest.stat().st_size == src.stat().st_size:
                src.unlink(missing_ok=True)  # the other process already put the same file there
                return
            time.sleep(0.5 * (i + 1))
    os.replace(src, dest)


def _atomic_download_candidates_inner(
    urls: list[str],
    dest: Path,
    header_candidates: list[dict[str, str]] | Callable[[str], list[dict[str, str]]],
    timeout: int,
    *,
    expected_sha256: str | None,
    expected_size: int | None,
    retries: int,
    deadline: float,
    t_start: float,
    progress: dict,
    part_path: Path | None = None,
) -> Path:
    def _left() -> float:
        return deadline - (time.monotonic() - t_start)

    if dest.is_file() and dest.stat().st_size > 0:
        archive_ok = dest.suffix.lower() not in (".pptx", ".zip") or zipfile.is_zipfile(dest)
        json_ok = dest.suffix.lower() != ".json" or _json_file_ok(dest)
        size_ok = expected_size is None or dest.stat().st_size == int(expected_size)
        sha_ok = size_ok and (not expected_sha256 or compute_sha256(dest).lower() == expected_sha256.lower())
        if archive_ok and json_ok and sha_ok:
            return dest
        dest.unlink(missing_ok=True)
    dest.parent.mkdir(parents=True, exist_ok=True)
    if part_path is None:
        part_path = dest.parent / f".{dest.name}.part"
    multi_mirror = len(urls) > 1
    last_exc: Exception | None = None
    last_http_code: int | None = None
    last_vault_err: VaultError | None = None

    for url_idx, url in enumerate(urls):
        if url_idx > 0 and part_path.is_file():
            # Do not carry partial payloads across different mirror origins on HTTP failures.
            part_path.unlink(missing_ok=True)
        hcands = (header_candidates(url) if callable(header_candidates) else header_candidates) or [{}]
        for attempt in range(max(1, retries)):
            if attempt > 0:
                time.sleep(max(0.0, min(4.0, 0.8 * (2 ** (attempt - 1)), _left())))
            if _left() <= 0:
                raise _DownloadDeadline()
            retry_this_url = False
            stall_skip = False
            for h_idx, hdrs in enumerate(hcands):
                req_headers = {"User-Agent": "openppt/0.3", **(hdrs or {})}
                offset = part_path.stat().st_size if part_path.is_file() else 0
                if offset > 0 and url.startswith(("http://", "https://")):
                    req_headers["Range"] = f"bytes={offset}-"
                req = urllib.request.Request(url, headers=req_headers)
                if _left() <= 0:
                    raise _DownloadDeadline()
                try:
                    length_verified = False
                    with urllib.request.urlopen(req, timeout=max(1.0, min(float(timeout), _left()))) as resp:
                        status = getattr(resp, "status", 200) or 200
                        expected_total: int | None = None
                        expected_body: int | None = None
                        append = False
                        if status == 206:
                            crange = _parse_content_range(resp.headers.get("Content-Range"))
                            if offset > 0 and (crange is None or crange[0] != offset):
                                # Server resumed at an unexpected offset: the partial file is unusable.
                                part_path.unlink(missing_ok=True)
                                last_vault_err = VaultError(
                                    "VAULT_BAD_RANGE", f"Unexpected Content-Range resuming {dest.name}"
                                )
                                retry_this_url = True
                                break
                            if crange is not None:
                                expected_body = crange[1] - crange[0] + 1
                                expected_total = crange[2]
                            append = offset > 0
                        else:
                            cl = resp.headers.get("Content-Length")
                            if cl and cl.isdigit():
                                expected_body = int(cl)
                                expected_total = expected_body
                        written = 0
                        base_have = offset if append else 0
                        if expected_total is not None:
                            progress["total"] = expected_total
                        win_t, win_b = time.monotonic(), 0
                        with open(part_path, "ab" if append else "wb") as fh:
                            while True:
                                chunk = resp.read(65536)
                                if not chunk:
                                    break
                                fh.write(chunk)
                                written += len(chunk)
                                progress["have"] = base_have + written
                                now = time.monotonic()
                                if now - progress["last"] >= _PROGRESS_EVERY_S:
                                    progress["last"] = now
                                    print(
                                        _progress_line(dest.name, base_have + written, progress["total"], now - t_start),
                                        file=sys.stderr, flush=True,
                                    )
                                if now - t_start > deadline:
                                    raise _DownloadDeadline()
                                if now - win_t >= _STALL_WINDOW_S:
                                    if multi_mirror and url_idx + 1 < len(urls) and (written - win_b) / (now - win_t) < _STALL_BPS:
                                        # crawling: the next mirror gets its turn (from zero, never mixed origins)
                                        raise _MirrorStall()
                                    win_t, win_b = now, written
                    if expected_body is not None and written != expected_body:
                        # Silent truncation: keep .part so the next attempt can Range-resume.
                        raise http.client.IncompleteRead(b"x" * written, expected_body - written)
                    final_size = part_path.stat().st_size if part_path.is_file() else 0
                    if expected_total is not None and final_size != expected_total:
                        raise http.client.IncompleteRead(b"x" * final_size, max(0, expected_total - final_size))
                    length_verified = expected_total is not None
                    if not part_path.is_file() or part_path.stat().st_size == 0:
                        part_path.unlink(missing_ok=True)
                        last_vault_err = VaultError("VAULT_EMPTY_DOWNLOAD", f"Empty response fetching {dest.name}")
                        retry_this_url = True
                        break
                    if expected_size is not None and part_path.stat().st_size != int(expected_size):
                        part_path.unlink(missing_ok=True)
                        last_vault_err = VaultError(
                            "VAULT_SIZE_MISMATCH",
                            f"Size mismatch for {dest.name}: expected {int(expected_size)} bytes, "
                            f"got {final_size}",
                        )
                        retry_this_url = True
                        break
                    if expected_sha256:
                        actual = compute_sha256(part_path).lower()
                        if actual != expected_sha256.lower():
                            part_path.unlink(missing_ok=True)
                            last_vault_err = VaultError(
                                "VAULT_CHECKSUM_MISMATCH",
                                f"SHA-256 mismatch for {dest.name}: expected {expected_sha256[:12]}, got {actual[:12]}",
                            )
                            retry_this_url = True
                            break
                    if dest.suffix.lower() in (".pptx", ".zip") and not zipfile.is_zipfile(part_path):
                        if length_verified or not _starts_like_zip(part_path):
                            # Full length arrived and it is still not a zip, or it is no zip at all (an HTML
                            # error page): drop it, a Range resume would only extend the poison.
                            part_path.unlink(missing_ok=True)
                        last_vault_err = VaultError(
                            "VAULT_CORRUPT_ZIP",
                            f"Downloaded archive invalid/truncated: {dest.name}",
                        )
                        retry_this_url = True
                        break
                    if dest.suffix.lower() == ".json" and not _json_file_ok(part_path):
                        if length_verified:
                            part_path.unlink(missing_ok=True)
                        last_vault_err = VaultError(
                            "VAULT_CORRUPT_JSON",
                            f"Downloaded JSON invalid/truncated: {dest.name}",
                        )
                        retry_this_url = True
                        break
                    _replace_into(part_path, dest)
                    return dest
                except _MirrorStall:
                    last_exc = TimeoutError(f"{_mirror_key(url)} 太慢")
                    last_http_code = None
                    last_vault_err = None
                    stall_skip = True
                    break
                except urllib.error.HTTPError as exc:
                    last_exc = exc
                    last_http_code = exc.code
                    last_vault_err = None
                    if exc.code in (401, 403) and h_idx + 1 < len(hcands):
                        continue
                    if exc.code == 416:
                        part_path.unlink(missing_ok=True)
                        retry_this_url = True
                        break
                    if exc.code in (429, 500, 502, 503, 504):
                        retry_this_url = True
                        break
                    break
                except (
                    urllib.error.URLError,
                    http.client.IncompleteRead,
                    http.client.HTTPException,
                    ssl.SSLError,
                    TimeoutError,
                    OSError,
                ) as exc:
                    # Keep .part intact on IncompleteRead / TLS drop so Range resumes next attempt.
                    last_exc = exc
                    last_http_code = None
                    last_vault_err = None
                    retry_this_url = True
                    break
            if stall_skip or not retry_this_url:
                break

    if last_vault_err is not None:
        raise last_vault_err
    if last_http_code in (401, 403):
        raise VaultError("VAULT_AUTH_FAILED", f"Authentication rejected ({last_http_code}) accessing {dest.name}") from None
    if last_http_code is not None:
        raise VaultError("VAULT_HTTP_ERROR", f"HTTP {last_http_code} fetching {dest.name}") from None
    reason = getattr(last_exc, "reason", last_exc) if last_exc is not None else "unknown error"
    raise VaultError("VAULT_NETWORK_ERROR", f"Network failure fetching {dest.name}: {reason}") from None


def _atomic_download(
    url: str,
    dest: Path,
    headers: dict[str, str] | None = None,
    timeout: int = 60,
    *,
    expected_sha256: str | None = None,
) -> Path:
    return _atomic_download_candidates(
        [url],
        dest,
        [headers or {}],
        timeout=timeout,
        expected_sha256=expected_sha256,
    )


class HFScientificVault:
    """Connector for Hugging Face scientific PPTX template & open-source font repository."""

    def __init__(
        self,
        repo_id: str = "Luohui1/scientific-pptx-templates",
        token: str | None = None,
        cache_dir: Path | None = None,
    ) -> None:
        self.repo_id = repo_id
        self._token = token if token is not None else get_secret("HF_TOKEN")
        self.cache_dir = cache_dir or (get_cache_root() / "hf_scientific")
        self.cache_dir.mkdir(parents=True, exist_ok=True)

    def _headers(self) -> dict[str, str]:
        return {"Authorization": f"Bearer {self._token}"} if self._token else {}

    def _header_candidates(self) -> list[dict[str, str]]:
        return [{"Authorization": f"Bearer {self._token}"}, {}] if self._token else [{}]

    def _candidate_urls(self, rel_path: str) -> list[str]:
        clean = rel_path.replace("\\", "/").lstrip("/")
        encoded = urllib.parse.quote(clean, safe="/")
        bases: list[str] = []
        env_ep = (os.environ.get("OPENPPT_HF_ENDPOINT") or os.environ.get("HF_ENDPOINT") or "").strip().rstrip("/")
        for candidate in (env_ep, "https://huggingface.co", "https://hf-mirror.com"):
            if candidate and candidate not in bases:
                bases.append(candidate)
        return [f"{base}/datasets/{self.repo_id}/resolve/main/{encoded}" for base in bases]

    def _resolve_url(self, rel_path: str) -> str:
        return self._candidate_urls(rel_path)[0]

    def fetch_file(self, rel_path: str, timeout: int = 90) -> Path:
        dest = self.cache_dir / _safe_rel_path(rel_path)
        return _atomic_download_candidates(
            self._candidate_urls(rel_path),
            dest,
            self._header_candidates(),
            timeout=max(60, int(timeout)),
            rank_dir=self.cache_dir,
        )

    def fetch_manifest(self) -> dict:
        path = self.fetch_file("manifest_scientific_v24.json", timeout=45)
        return json.loads(path.read_text(encoding="utf-8"))

    def fetch_fonts(self, names: list[str] | None = None) -> list[Path]:
        default_fonts = [
            "fonts/FONT_LICENSES.md",
            "fonts/SourceHanSansCN-Regular.otf",
            "fonts/SourceHanSansCN-Bold.otf",
            "fonts/SourceHanSansCN-Heavy.otf",
            "fonts/SourceHanSerifCN-Bold-2.otf",
            "fonts/FontquanXinYiGuanHeiTi-Regular.ttf",
            "fonts/云峰飞云体.ttf",
        ]
        targets = names or default_fonts
        paths: list[Path] = []
        for rel in targets:
            rel_norm = rel if rel.startswith("fonts/") else f"fonts/{rel}"
            paths.append(self.fetch_file(rel_norm, timeout=120))
        return paths

    def select_representative_templates(self, limit: int = 16, max_mb: float = 16.0) -> list[dict]:
        manifest = self.fetch_manifest()
        items = list(manifest.get("templates", []))
        priority_buckets = [
            "国家自然科学申报PPT",
            "自然科学基金科研申报PPT",
            "人才申报答辩PPT模板",
            "教授副教授职称评审PPT模板",
            "重点项目结题答辩PPT",
            "文献汇报ppt1",
            "广东科学进步奖",
            "科研报告ppt-原子显微镜",
            "学术精选静态",
            "论文答辩汇报",
        ]
        chosen: list[dict] = []
        seen_paths: set[str] = set()
        for bucket in priority_buckets:
            matches = [
                t for t in items
                if bucket in t.get("path", "") and t.get("slim_mb", 99.0) <= max_mb and t.get("path") not in seen_paths
            ]
            matches.sort(key=lambda x: (-min(30, x.get("slides", 0)), x.get("slim_mb", 99.0)))
            for m in matches[:2]:
                chosen.append(m)
                seen_paths.add(m["path"])
                if len(chosen) >= limit:
                    return chosen
        remaining = [
            t for t in items
            if t.get("path") not in seen_paths and t.get("slim_mb", 99.0) <= max_mb and t.get("slides", 0) >= 10
        ]
        remaining.sort(key=lambda x: x.get("slim_mb", 99.0))
        for m in remaining:
            chosen.append(m)
            seen_paths.add(m["path"])
            if len(chosen) >= limit:
                break
        return chosen

    def fetch_template(self, rel_path: str) -> Path:
        return self.fetch_file(rel_path, timeout=120)


class MSCoolVault:
    """Connector for 3D flagship PPTX & capsule vault (HF primary + mirror + ModelScope fallback)."""

    DEFAULT_HF_REPO = "Luohui1/pptx-cool-vault-v13"
    DEFAULT_MS_REPO = "KongFU0/pptx-cool-vault-v13"

    def __init__(
        self,
        repo_id: str = DEFAULT_HF_REPO,
        token: str | None = None,
        cache_dir: Path | None = None,
        *,
        ms_repo_id: str = DEFAULT_MS_REPO,
        ms_token: str | None = None,
    ) -> None:
        self.repo_id = repo_id
        if repo_id.lower().startswith("kongfu0/"):
            self.hf_repo_id = self.DEFAULT_HF_REPO
            self.ms_repo_id = repo_id
        else:
            self.hf_repo_id = repo_id
            self.ms_repo_id = ms_repo_id
        self._explicit_token = token is not None or ms_token is not None
        self._hf_token = token if token is not None else get_secret("HF_TOKEN")
        self._ms_token = ms_token if ms_token is not None else get_secret("MODELSCOPE_API_TOKEN")
        # Kept None when no explicit/env token is set; never shared blindly across HF and ModelScope.
        self._token = token if token is not None else (self._hf_token or self._ms_token)
        self.cache_dir = cache_dir or (get_cache_root() / "ms_cool")
        self.cache_dir.mkdir(parents=True, exist_ok=True)

    def _hf_bases(self) -> list[str]:
        bases: list[str] = []
        env_ep = (os.environ.get("OPENPPT_HF_ENDPOINT") or os.environ.get("HF_ENDPOINT") or "").strip().rstrip("/")
        for candidate in (env_ep, "https://huggingface.co", "https://hf-mirror.com"):
            if candidate and candidate not in bases:
                bases.append(candidate)
        return bases

    def _headers_for_url(self, url: str) -> list[dict[str, str]]:
        """Isolate credentials per host; try anonymous first on public v13 vaults unless explicit token passed."""
        tok = self._ms_token if _is_modelscope_url(url) else self._hf_token
        if not tok:
            return [{}]
        auth_hdr = {"Authorization": f"Bearer {tok}"}
        return [auth_hdr, {}] if self._explicit_token else [{}, auth_hdr]

    def _candidate_urls(self, rel_path: str) -> list[str]:
        clean = rel_path.replace("\\", "/").lstrip("/")
        q_path = urllib.parse.quote(clean, safe="/")
        urls = [f"{base}/datasets/{self.hf_repo_id}/resolve/main/{q_path}" for base in self._hf_bases()]
        # The resolve URL honours Range (resume, parallel pieces); the repo/files API answers 200 with the whole file.
        urls.append(f"https://modelscope.cn/datasets/{self.ms_repo_id}/resolve/master/{q_path}")
        urls.append(
            f"https://modelscope.cn/api/v1/datasets/{self.ms_repo_id}/repo/files?Revision=master&FilePath={q_path}"
        )
        return urls

    def _manifest_meta(self, rel: str) -> tuple[str | None, int | None]:
        """(sha256, approximate bytes) of a deck / capsule from the local ``manifest_v12.json`` (never downloads)."""
        mf = self.cache_dir / "manifest_v12.json"
        try:
            st = mf.stat()
        except OSError:
            return None, None
        key = (str(mf), st.st_mtime_ns)
        meta = _MANIFEST_META.get(key)
        if meta is None:
            meta = {}
            try:
                d = json.loads(mf.read_text(encoding="utf-8"))
                for e in list(d.get("decks") or []) + list(d.get("capsules") or []):
                    vp = str(e.get("vault_path") or e.get("path") or "").lstrip("/")
                    if vp:
                        mb = e.get("slim_mb") or e.get("mb") or e.get("size_mb")
                        sz = e.get("size") or e.get("bytes")
                        meta[vp] = (
                            str(e.get("sha256") or "") or None,
                            int(sz) if isinstance(sz, (int, float)) and sz else (int(float(mb) * 1048576) if mb else None),
                        )
            except (OSError, ValueError, TypeError):
                meta = {}
            _MANIFEST_META.clear()
            _MANIFEST_META[key] = meta
        return meta.get(rel, (None, None))

    @staticmethod
    def _normalize_tree_entries(payload: object) -> list[dict]:
        items: list[dict] = []
        if isinstance(payload, list):
            for raw in payload:
                if not isinstance(raw, dict):
                    continue
                rel_p = str(raw.get("path") or "").lstrip("/")
                raw_t = str(raw.get("type") or "file").lower()
                norm_t = "directory" if raw_t in ("directory", "dir", "tree") else "file"
                sz = int(raw.get("size") or (raw.get("lfs") or {}).get("size") or 0)
                nm = Path(rel_p).name
                items.append({
                    "path": rel_p,
                    "name": nm,
                    "type": norm_t,
                    "size": sz,
                    "Path": rel_p,
                    "Name": nm,
                    "Type": norm_t,
                    "Size": sz,
                })
            return items

        ms_files = list((((payload if isinstance(payload, dict) else {}) or {}).get("Data") or {}).get("Files") or [])
        for raw in ms_files:
            if not isinstance(raw, dict):
                continue
            rel_p = str(raw.get("Path") or raw.get("path") or "").lstrip("/")
            raw_t = str(raw.get("Type") or raw.get("type") or "blob").lower()
            norm_t = "directory" if raw_t in ("tree", "dir", "directory") else "file"
            sz = int(raw.get("Size") or raw.get("size") or 0)
            nm = str(raw.get("Name") or Path(rel_p).name)
            items.append({
                "path": rel_p,
                "name": nm,
                "type": norm_t,
                "size": sz,
                "Path": rel_p,
                "Name": nm,
                "Type": norm_t,
                "Size": sz,
            })
        return items

    def list_tree(self, root: str = "", page_size: int = 100) -> list[dict]:
        clean_root = root.replace("\\", "/").strip("/")
        q_root = urllib.parse.quote(clean_root, safe="/")
        tree_suffix = f"/{q_root}" if q_root else ""
        tree_urls = [f"{base}/api/datasets/{self.hf_repo_id}/tree/main{tree_suffix}" for base in self._hf_bases()]
        tree_urls.append(
            f"https://modelscope.cn/api/v1/datasets/{self.ms_repo_id}/repo/tree"
            f"?Revision=master&Root={q_root}&PageSize={page_size}"
        )

        last_net_exc: Exception | None = None
        last_http_code: int | None = None
        for url in tree_urls:
            hcands = self._headers_for_url(url)
            for attempt in range(2):
                if attempt > 0:
                    time.sleep(0.8)
                retry_attempt = False
                for idx, hdrs in enumerate(hcands):
                    req = urllib.request.Request(url, headers={"User-Agent": "openppt/0.3", **hdrs})
                    try:
                        with urllib.request.urlopen(req, timeout=30) as resp:
                            payload = json.loads(resp.read().decode("utf-8"))
                        return self._normalize_tree_entries(payload)
                    except urllib.error.HTTPError as exc:
                        last_http_code = exc.code
                        if exc.code in (401, 403) and idx + 1 < len(hcands):
                            continue
                        if exc.code in (429, 500, 502, 503, 504):
                            retry_attempt = True
                            break
                        break
                    except (
                        urllib.error.URLError,
                        http.client.HTTPException,
                        TimeoutError,
                        ssl.SSLError,
                        OSError,
                    ) as exc:
                        last_net_exc = exc
                        retry_attempt = True
                        break
                if not retry_attempt:
                    break

        if last_http_code in (401, 403):
            raise VaultError("VAULT_AUTH_FAILED", f"Vault auth rejected ({last_http_code}) listing {root}") from None
        if last_http_code is not None:
            raise VaultError("VAULT_HTTP_ERROR", f"Vault HTTP {last_http_code} listing {root}") from None
        reason = getattr(last_net_exc, "reason", last_net_exc) if last_net_exc is not None else "unknown error"
        raise VaultError("VAULT_NETWORK_ERROR", f"Vault network error listing {root}: {reason}") from None

    def fetch_file(
        self,
        rel_path: str,
        timeout: int = 120,
        *,
        expected_sha256: str | None = None,
        expected_size: int | None = None,
    ) -> Path:
        clean = rel_path.replace("\\", "/").lstrip("/")
        dest = self.cache_dir / _safe_rel_path(clean)
        m_sha, m_size = self._manifest_meta(clean)
        return _atomic_download_candidates(
            self._candidate_urls(clean),
            dest,
            self._headers_for_url,
            timeout=timeout,
            expected_sha256=expected_sha256,
            expected_size=expected_size,
            approx_size=m_size,
            # every finished, resumed or cached deck is checked: the manifest hash, else every zip member
            # (some manifest hashes are stale while the file is intact, so a mismatch alone is no verdict)
            manifest_sha256=m_sha,
            rank_dir=self.cache_dir,
        )

    def fetch_fonts_manifest(self) -> dict:
        path = self.fetch_file("fonts/FONTS_MANIFEST.json", timeout=45)
        return json.loads(path.read_text(encoding="utf-8"))

    @staticmethod
    def _font_entry_valid(fp: Path, entry: dict) -> bool:
        if not fp.is_file():
            return False
        size_mb = float(entry.get("size_mb") or 0.0)
        min_bytes = max(10_000, int(size_mb * 1024 * 1024 * 0.80)) if size_mb > 0 else 10_000
        if fp.stat().st_size < min_bytes:
            return False
        try:
            with open(fp, "rb") as fh:
                head4 = fh.read(4)
            if head4 not in (b"\x00\x01\x00\x00", b"OTTO", b"ttcf", b"true"):
                return False
            ImageFont.truetype(str(fp), 20).getname()
            return True
        except Exception:
            return False

    def fetch_fonts(
        self,
        names: list[str] | None = None,
        core_only: bool = False,
        *,
        force_verify: bool = False,
    ) -> list[Path]:
        core_files = {
            "YouSheBiaoTiHei.ttf",
            "SlideTownsoul-Regular.ttf",
            "SlideXiaXingKai-Regular.ttf",
            "CKTKingKong.ttf",
            "HarmonyOS_SansSC_Regular.ttf",
            "HarmonyOS_SansSC_Medium.ttf",
            "HarmonyOS_SansSC_Bold.ttf",
            "OPPOSans-R.ttf",
            "OPPOSans-M.ttf",
            "OPPOSans-B.ttf",
            "OPPOSans-H.ttf",
            "SourceHanSerifSC-Heavy.ttf",
        }
        manifest = self.fetch_fonts_manifest()
        entries = list(manifest.get("fonts") or [])
        if names is not None:
            wanted = set(names)
            target_entries = [
                e for e in entries
                if e.get("file") in wanted or (e.get("pptx_whitelist_name") in wanted)
            ]
        elif core_only:
            target_entries = [e for e in entries if e.get("file") in core_files]
        else:
            target_entries = entries

        fonts_dir = self.cache_dir / "fonts"
        fonts_dir.mkdir(parents=True, exist_ok=True)
        target_paths = [fonts_dir / str(e["file"]) for e in target_entries]
        if target_entries and not force_verify and all(
            self._font_entry_valid(fonts_dir / str(e["file"]), e) for e in target_entries
        ):
            return target_paths

        zip_rel = str(manifest.get("vault_path") or "fonts/free_commercial_fonts_v12.zip")
        zip_sha = manifest.get("sha256")
        zip_path = self.fetch_file(zip_rel, timeout=300, expected_sha256=zip_sha)

        with zipfile.ZipFile(zip_path, "r") as zf:
            for info in zf.infolist():
                if info.is_dir():
                    continue
                base = Path(info.filename).name
                if not base or Path(base).suffix.lower() not in (".ttf", ".otf", ".ttc"):
                    continue
                dest_f = fonts_dir / base
                fd, tmp_name = tempfile.mkstemp(prefix=".ext_", dir=str(fonts_dir))
                tmp_path = Path(tmp_name)
                try:
                    with zf.open(info, "r") as src_fh, os.fdopen(fd, "wb") as dst_fh:
                        shutil.copyfileobj(src_fh, dst_fh, length=65536)
                    if tmp_path.stat().st_size == 0:
                        tmp_path.unlink(missing_ok=True)
                        continue
                    os.replace(tmp_path, dest_f)
                except Exception:
                    tmp_path.unlink(missing_ok=True)
                    raise

        bad_list = [
            str(e["file"])
            for e in target_entries
            if not self._font_entry_valid(fonts_dir / str(e["file"]), e)
        ]
        if bad_list:
            raise VaultError(
                "VAULT_FONT_CORRUPT",
                f"Font verification failed after extracting {zip_path.name}: {bad_list}",
            )
        return target_paths

    def fetch_bank(self) -> dict:
        path = self.fetch_file("catalog/cool_slide_bank_v11.json", timeout=60)
        return json.loads(path.read_text(encoding="utf-8"))

    def fetch_manifest_v12(self) -> dict:
        path = self.fetch_file("manifest_v12.json", timeout=60)
        return json.loads(path.read_text(encoding="utf-8"))

    def sync_flagship_donors(
        self,
        *,
        max_decks: int = 4,
        max_capsules: int = 24,
        max_deck_mb: float = 42.0,
        max_capsule_kb: float = 4500.0,
    ) -> dict[str, list[Path]]:
        """Download top-ranked compact flagship 3D decks & cool_score>=90 capsules into local cache."""
        manifest = self.fetch_manifest_v12()
        preferred_codes = ("D009", "D018", "D007", "D021", "D001", "D013", "D006")
        decks_all = list(manifest.get("decks") or [])
        deck_by_code = {d.get("deck_code"): d for d in decks_all if d.get("deck_code")}

        chosen_decks: list[dict] = []
        seen_decks: set[str] = set()
        for code in preferred_codes:
            d = deck_by_code.get(code)
            if d and float(d.get("slim_mb", 999.0)) <= max_deck_mb and d.get("vault_path"):
                chosen_decks.append(d)
                seen_decks.add(code)
                if len(chosen_decks) >= max_decks:
                    break
        if len(chosen_decks) < max_decks:
            rest = [
                d for d in decks_all
                if d.get("deck_code") not in seen_decks
                and d.get("polarity") == "dark"
                and float(d.get("slim_mb", 999.0)) <= max_deck_mb
                and d.get("vault_path")
            ]
            rest.sort(key=lambda x: (-float(x.get("deck_cool_score", 0.0)), float(x.get("slim_mb", 999.0))))
            chosen_decks.extend(rest[: max_decks - len(chosen_decks)])

        deck_paths: list[Path] = []
        for d in chosen_decks:
            deck_paths.append(self.fetch_file(d["vault_path"], timeout=240))

        target_scenes = (
            "pain_points",
            "tech_architecture",
            "process_workflow",
            "market_charts",
            "comparison_table",
            "finance_equity",
            "patents_awards",
            "timeline_roadmap",
            "toc",
            "cover",
            "closing",
        )
        capsules_all = list(manifest.get("capsules") or [])
        by_scene: dict[str, list[dict]] = {s: [] for s in target_scenes}
        for c in capsules_all:
            sc = c.get("scene")
            if sc in by_scene and float(c.get("size_kb", 99999.0)) <= max_capsule_kb and c.get("vault_path"):
                if c.get("polarity") == "dark" or sc in ("cover", "closing"):
                    by_scene[sc].append(c)
        for sc in by_scene:
            by_scene[sc].sort(
                key=lambda x: (
                    -round(float(x.get("cool_score", 0.0)), 1),
                    0 if str(x.get("deck_code", "")) in ("D001", "D002", "D007", "D009", "D018", "D057", "D049") else 1,
                    float(x.get("size_kb", 99999.0)),
                )
            )

        chosen_caps: list[dict] = []
        seen_caps: set[str] = set()
        round_idx = 0
        while len(chosen_caps) < max_capsules:
            added = False
            for sc in target_scenes:
                lst = by_scene[sc]
                if round_idx < len(lst):
                    cand = lst[round_idx]
                    cid = cand.get("capsule_id", cand["vault_path"])
                    if cid not in seen_caps:
                        chosen_caps.append(cand)
                        seen_caps.add(cid)
                        added = True
                        if len(chosen_caps) >= max_capsules:
                            break
            if not added:
                break
            round_idx += 1

        cap_paths: list[Path] = []
        for c in chosen_caps:
            cap_paths.append(self.fetch_file(c["vault_path"], timeout=120))

        return {"decks": deck_paths, "capsules": cap_paths}

    def select_representative_capsules(self, limit: int = 32, max_mb: float = 14.0) -> list[dict]:
        scenes = [
            "pain_points",
            "tech_architecture",
            "process_workflow",
            "business_model",
            "timeline_roadmap",
            "team_org",
            "finance_equity",
            "market_overview",
            "patents_awards",
            "case_impact",
            "comparison_table",
            "toc",
            "cover",
            "closing",
        ]
        chosen: list[dict] = []
        max_bytes = int(max_mb * 1024 * 1024)
        for scene in scenes:
            entries = self.list_tree(f"capsules/{scene}", page_size=40)
            pptx_entries = [
                e for e in entries
                if e.get("type", "file") == "file"
                and str(e.get("path", "")).endswith(".pptx")
                and 0 < int(e.get("size") or 0) <= max_bytes
            ]
            pptx_entries.sort(key=lambda e: int(e.get("size") or 0))
            for e in pptx_entries[:3]:
                rel_p = str(e["path"])
                chosen.append({
                    "scene": scene,
                    "name": str(e.get("name") or Path(rel_p).name),
                    "path": rel_p,
                    "size_bytes": int(e.get("size") or 0),
                })
                if len(chosen) >= limit:
                    return chosen
        return chosen

    def select_compact_full_decks(self, limit: int = 3, max_mb: float = 35.0) -> list[dict]:
        entries = self.list_tree("decks_full", page_size=200)
        max_bytes = int(max_mb * 1024 * 1024)
        valid = [
            e for e in entries
            if e.get("type", "file") == "file"
            and str(e.get("path", "")).endswith(".pptx")
            and 0 < int(e.get("size") or 0) <= max_bytes
        ]
        valid.sort(key=lambda e: int(e.get("size") or 0))
        return [
            {
                "name": str(e.get("name") or Path(str(e["path"])).name),
                "path": str(e["path"]),
                "size_bytes": int(e.get("size") or 0),
            }
            for e in valid[:limit]
        ]


class LocalFolderVault:
    """Mount any user-provided local directory of `.pptx` templates."""

    def __init__(self, folder: Path) -> None:
        self.folder = Path(folder)
        if not self.folder.is_dir():
            raise VaultError("LOCAL_VAULT_MISSING", f"Template folder not found: {self.folder}")

    def list_templates(self, limit: int | None = None) -> list[Path]:
        files = sorted(self.folder.rglob("*.pptx"))
        return files[:limit] if limit is not None else files
