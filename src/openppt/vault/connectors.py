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


def _atomic_download_candidates(
    urls: list[str],
    dest: Path,
    header_candidates: list[dict[str, str]] | Callable[[str], list[dict[str, str]]],
    timeout: int = 90,
    *,
    expected_sha256: str | None = None,
    retries: int = 4,
) -> Path:
    if dest.is_file() and dest.stat().st_size > 0:
        archive_ok = dest.suffix.lower() not in (".pptx", ".zip") or zipfile.is_zipfile(dest)
        sha_ok = not expected_sha256 or compute_sha256(dest).lower() == expected_sha256.lower()
        if archive_ok and sha_ok:
            return dest
        dest.unlink(missing_ok=True)
    dest.parent.mkdir(parents=True, exist_ok=True)
    part_path = dest.parent / f".{dest.name}.part"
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
                time.sleep(min(4.0, 0.8 * (2 ** (attempt - 1))))
            retry_this_url = False
            for h_idx, hdrs in enumerate(hcands):
                req_headers = {"User-Agent": "openppt/0.3", **(hdrs or {})}
                offset = part_path.stat().st_size if part_path.is_file() else 0
                if offset > 0 and url.startswith(("http://", "https://")):
                    req_headers["Range"] = f"bytes={offset}-"
                req = urllib.request.Request(url, headers=req_headers)
                try:
                    with urllib.request.urlopen(req, timeout=timeout) as resp:
                        status = getattr(resp, "status", 200) or 200
                        mode = "ab" if (status == 206 and offset > 0) else "wb"
                        with open(part_path, mode) as fh:
                            shutil.copyfileobj(resp, fh, length=65536)
                    if not part_path.is_file() or part_path.stat().st_size == 0:
                        part_path.unlink(missing_ok=True)
                        last_vault_err = VaultError("VAULT_EMPTY_DOWNLOAD", f"Empty response fetching {dest.name}")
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
                        part_path.unlink(missing_ok=True)
                        last_vault_err = VaultError(
                            "VAULT_CORRUPT_ZIP",
                            f"Downloaded archive invalid/truncated: {dest.name}",
                        )
                        retry_this_url = True
                        break
                    os.replace(part_path, dest)
                    return dest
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
            if not retry_this_url:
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
        urls.append(
            f"https://modelscope.cn/api/v1/datasets/{self.ms_repo_id}/repo/files?Revision=master&FilePath={q_path}"
        )
        urls.append(f"https://modelscope.cn/datasets/{self.ms_repo_id}/resolve/master/{q_path}")
        return urls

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
    ) -> Path:
        clean = rel_path.replace("\\", "/").lstrip("/")
        dest = self.cache_dir / _safe_rel_path(clean)
        return _atomic_download_candidates(
            self._candidate_urls(clean),
            dest,
            self._headers_for_url,
            timeout=timeout,
            expected_sha256=expected_sha256,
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
