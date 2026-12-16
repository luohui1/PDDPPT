"""Cross-platform font installation, Windows registry/GDI loading, SHA-256 sync & completeness audit."""
from __future__ import annotations

import ctypes
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from typing import Any

from PIL import ImageFont

from ..errors import VaultError
from .connectors import MSCoolVault
from .credentials import get_cache_root

HWND_BROADCAST = 0xFFFF
WM_FONTCHANGE = 0x001D
SMTO_ABORTIFHUNG = 0x0002

CORE_FONT_FILES: set[str] = {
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

_FONT_MAGICS = (b"\x00\x01\x00\x00", b"OTTO", b"ttcf", b"true")
_LOADED_CACHE_ROOTS: set[str] = set()


def _resolve_ms_root(cache_dir: Path | None = None) -> Path:
    if cache_dir is None:
        return get_cache_root() / "ms_cool"
    p = Path(cache_dir)
    if p.name == "ms_cool" or (p / "catalog").is_dir() or (p / "manifest_v12.json").is_file():
        return p
    return p / "ms_cool"


def _get_os_user_fonts_dir() -> Path | None:
    if os.name == "nt":
        local_app = os.environ.get("LOCALAPPDATA")
        return (Path(local_app) / "Microsoft" / "Windows" / "Fonts") if local_app else None
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Fonts"
    if os.name == "posix":
        return Path.home() / ".local" / "share" / "fonts" / "openppt"
    return None


def _is_parseable_font_file(fp: Path, expected_size_mb: float | None = None) -> tuple[bool, str, str]:
    """Validate minimum size, SFNT header magic, and FreeType family/style parse."""
    if not fp.is_file():
        return False, "", ""
    min_bytes = max(10_000, int(expected_size_mb * 1024 * 1024 * 0.80)) if expected_size_mb else 10_000
    try:
        if fp.stat().st_size < min_bytes:
            return False, "", ""
        with open(fp, "rb") as fh:
            if fh.read(4) not in _FONT_MAGICS:
                return False, "", ""
        fam, sty = ImageFont.truetype(str(fp), 20).getname()
        return True, str(fam or fp.stem).strip(), str(sty or "Regular").strip()
    except Exception:
        return False, "", ""


def _copy_valid_cache_fonts_to_os(cache_dir: Path | None = None) -> tuple[Path | None, list[Path], bool]:
    user_fonts = _get_os_user_fonts_dir()
    if user_fonts is None:
        return None, [], False
    user_fonts.mkdir(parents=True, exist_ok=True)

    copied_any = False
    root = Path(cache_dir) if cache_dir else get_cache_root()
    if root.is_dir():
        for fdir in root.rglob("fonts"):
            if not fdir.is_dir():
                continue
            for src_f in fdir.iterdir():
                if not src_f.is_file() or src_f.suffix.lower() not in (".ttf", ".otf", ".ttc"):
                    continue
                ok, _, _ = _is_parseable_font_file(src_f)
                if not ok:
                    continue
                dst_f = user_fonts / src_f.name
                if not dst_f.exists() or dst_f.stat().st_size == 0:
                    try:
                        shutil.copy2(src_f, dst_f)
                        copied_any = True
                    except OSError:
                        pass

    font_files = sorted(
        f for f in user_fonts.iterdir()
        if f.is_file() and f.suffix.lower() in (".ttf", ".otf", ".ttc")
    )
    return user_fonts, font_files, copied_any


def _collect_font_files(cache_dir: Path | None = None) -> tuple[Path | None, list[Path]]:
    """Copy verified cached fonts to OS user font dir and list all installed `.ttf`/`.otf`/`.ttc` files."""
    user_fonts, font_files, _ = _copy_valid_cache_fonts_to_os(cache_dir)
    return user_fonts, font_files


def ensure_windows_user_fonts_registered(cache_dir: Path | None = None) -> dict[str, Any]:
    """Install cached fonts into the OS user font directory and register them (Windows HKCU + GDI / Linux fc-cache)."""
    user_fonts, font_files, copied_any = _copy_valid_cache_fonts_to_os(cache_dir)
    if os.name != "nt":
        if os.name == "posix" and sys.platform != "darwin" and copied_any and user_fonts and shutil.which("fc-cache"):
            subprocess.run(["fc-cache", "-f", str(user_fonts)], check=False, timeout=30, capture_output=True)
        return {
            "platform": os.name,
            "user_fonts_dir": str(user_fonts) if user_fonts else None,
            "scanned": len(font_files),
            "newly_registered": [],
            "gdi_loaded": 0,
        }

    import winreg

    if not font_files:
        return {"platform": "nt", "scanned": 0, "newly_registered": [], "gdi_loaded": 0}

    existing_filenames: set[str] = set()
    reg_subkey = r"Software\Microsoft\Windows NT\CurrentVersion\Fonts"
    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        try:
            with winreg.OpenKey(hive, reg_subkey) as key:
                idx = 0
                while True:
                    try:
                        _, val, _ = winreg.EnumValue(key, idx)
                        idx += 1
                        if isinstance(val, str) and val.strip():
                            existing_filenames.add(Path(val).name.lower())
                    except OSError:
                        break
        except OSError:
            pass

    newly_registered: list[str] = []
    reg_errors: list[str] = []
    gdi_loaded = 0

    try:
        key_rw = winreg.CreateKey(winreg.HKEY_CURRENT_USER, reg_subkey)
    except OSError:
        key_rw = None

    try:
        gdi32 = ctypes.windll.gdi32
        user32 = ctypes.windll.user32
        gdi32.AddFontResourceW.argtypes = [ctypes.c_wchar_p]
        gdi32.AddFontResourceW.restype = ctypes.c_int

        for f in font_files:
            loaded = gdi32.AddFontResourceW(str(f))
            if loaded > 0:
                gdi_loaded += 1
            if f.name.lower() in existing_filenames:
                continue
            ok, fam, sty = _is_parseable_font_file(f)
            if not ok:
                continue
            ext_tag = "(OpenType)" if f.suffix.lower() == ".otf" else "(TrueType)"
            reg_name = f"{fam} {sty} {ext_tag}" if sty and sty.lower() != "regular" else f"{fam} {ext_tag}"

            if key_rw is not None:
                try:
                    winreg.SetValueEx(key_rw, reg_name, 0, winreg.REG_SZ, str(f.resolve()))
                    newly_registered.append(reg_name)
                    existing_filenames.add(f.name.lower())
                except OSError as exc:
                    reg_errors.append(f"{f.name}: {exc}")

        if newly_registered or gdi_loaded > 0:
            res = ctypes.c_ulong(0)
            user32.SendMessageTimeoutW(
                HWND_BROADCAST,
                WM_FONTCHANGE,
                0,
                0,
                SMTO_ABORTIFHUNG,
                200,
                ctypes.byref(res),
            )
    finally:
        if key_rw is not None:
            winreg.CloseKey(key_rw)

    return {
        "platform": "nt",
        "user_fonts_dir": str(user_fonts) if user_fonts else None,
        "scanned": len(font_files),
        "newly_registered": newly_registered,
        "gdi_loaded": gdi_loaded,
        "reg_errors": reg_errors,
    }


def _scan_os_installed_fonts() -> tuple[dict[str, Path], dict[tuple[str, str], Path]]:
    by_name: dict[str, Path] = {}
    by_fam_style: dict[tuple[str, str], Path] = {}

    user_fonts = _get_os_user_fonts_dir()
    dirs_to_scan: list[Path] = []
    if user_fonts and user_fonts.is_dir():
        dirs_to_scan.append(user_fonts)
    if os.name == "nt":
        win_fonts = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        if win_fonts.is_dir():
            dirs_to_scan.append(win_fonts)
    elif sys.platform == "darwin":
        for d in (Path("/Library/Fonts"), Path("/System/Library/Fonts")):
            if d.is_dir():
                dirs_to_scan.append(d)
    elif os.name == "posix":
        for d in (Path.home() / ".local" / "share" / "fonts", Path("/usr/share/fonts")):
            if d.is_dir():
                dirs_to_scan.append(d)

    for folder in dirs_to_scan:
        it = folder.iterdir() if os.name == "nt" else folder.rglob("*")
        for fp in it:
            if not fp.is_file() or fp.suffix.lower() not in (".ttf", ".otf", ".ttc"):
                continue
            by_name.setdefault(fp.name.lower(), fp)

    # Parse user-installed fonts (fast: dozens of files) to index family + style
    if user_fonts and user_fonts.is_dir():
        for fp in user_fonts.iterdir():
            if not fp.is_file() or fp.suffix.lower() not in (".ttf", ".otf", ".ttc"):
                continue
            ok, fam, sty = _is_parseable_font_file(fp)
            if ok and fam:
                by_fam_style.setdefault((fam.lower(), (sty or "regular").lower()), fp)

    return by_name, by_fam_style


def verify_font_pack(cache_dir: Path | None = None, *, check_all: bool = True) -> dict[str, Any]:
    """Verify vault font cache, SFNT binary headers, FreeType parseability, and OS registration."""
    ms_root = _resolve_ms_root(cache_dir)
    fonts_dir = ms_root / "fonts"
    man_path = fonts_dir / "FONTS_MANIFEST.json"
    if man_path.is_file():
        manifest = json.loads(man_path.read_text(encoding="utf-8"))
    else:
        manifest = MSCoolVault(cache_dir=ms_root).fetch_fonts_manifest()

    all_entries = list(manifest.get("fonts") or [])
    entries = all_entries if check_all else [e for e in all_entries if e.get("file") in CORE_FONT_FILES]
    zip_rel = str(manifest.get("vault_path") or "fonts/free_commercial_fonts_v12.zip")
    zip_path = ms_root / Path(zip_rel)

    os_by_name, os_by_fam_style = _scan_os_installed_fonts()

    verified_vault_count = 0
    installed_os_count = 0
    missing_or_corrupt: list[dict[str, Any]] = []
    per_font_rows: list[dict[str, Any]] = []

    for entry in entries:
        fname = str(entry.get("file") or "")
        size_mb = float(entry.get("size_mb") or 0.05)
        vault_fp = fonts_dir / fname
        vault_ok, fam, sty = _is_parseable_font_file(vault_fp, size_mb)
        if vault_ok:
            verified_vault_count += 1

        os_fp = os_by_name.get(fname.lower())
        if os_fp is None:
            key = (str(entry.get("ttf_family") or "").lower(), str(entry.get("ttf_style") or "Regular").lower())
            os_fp = os_by_fam_style.get(key)
        os_ok = False
        if os_fp is not None:
            os_ok, _, _ = _is_parseable_font_file(os_fp, size_mb)
        if os_ok:
            installed_os_count += 1

        row = {
            "file": fname,
            "whitelist_name": entry.get("pptx_whitelist_name"),
            "vault_valid": vault_ok,
            "os_installed": os_ok,
            "parsed_family": fam or None,
            "parsed_style": sty or None,
        }
        per_font_rows.append(row)
        if not vault_ok or not os_ok:
            reason = "missing_or_corrupt_in_vault" if not vault_ok else "not_installed_in_os"
            missing_or_corrupt.append({"file": fname, "vault_valid": vault_ok, "os_installed": os_ok, "reason": reason})

    complete = len(missing_or_corrupt) == 0 and len(entries) > 0
    receipt_path = fonts_dir / ".verified_v12.json"
    if complete and check_all:
        fonts_dir.mkdir(parents=True, exist_ok=True)
        receipt_path.write_text(
            json.dumps(
                {
                    "version": manifest.get("version"),
                    "sha256": manifest.get("sha256"),
                    "count": len(entries),
                    "complete": True,
                },
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )
    elif not complete and receipt_path.is_file():
        receipt_path.unlink(missing_ok=True)

    return {
        "complete": complete,
        "expected_count": len(entries),
        "verified_vault_count": verified_vault_count,
        "installed_os_count": installed_os_count,
        "zip_sha256_expected": manifest.get("sha256"),
        "zip_cached": zip_path.is_file(),
        "missing_or_corrupt": missing_or_corrupt,
        "fonts": per_font_rows,
    }


def sync_public_vault_fonts(cache_dir: Path | None = None, *, all_fonts: bool = True) -> list[Path]:
    """Download, SHA-256 verify, extract, install, and verify public commercial fonts."""
    ms_root = _resolve_ms_root(cache_dir)
    downloaded = MSCoolVault(cache_dir=ms_root).fetch_fonts(core_only=not all_fonts)
    ensure_windows_user_fonts_registered(cache_dir=cache_dir)
    report = verify_font_pack(cache_dir=cache_dir, check_all=all_fonts)
    if not report["complete"]:
        raise VaultError(
            "VAULT_FONT_INCOMPLETE",
            f"Font pack incomplete after sync: {report['missing_or_corrupt']}",
        )
    return downloaded


def ensure_profile_fonts_ready(cache_dir: Path | None = None) -> dict[str, Any]:
    """Fast check (<2 ms when receipt verified) that heals missing vault fonts automatically on first run."""
    ms_root = _resolve_ms_root(cache_dir)
    user_fonts = _get_os_user_fonts_dir()
    receipt = ms_root / "fonts" / ".verified_v12.json"
    probe_file = (user_fonts / "YouSheBiaoTiHei.ttf") if user_fonts else None
    probe_ok = bool(probe_file and probe_file.is_file() and probe_file.stat().st_size > 10_000)

    if receipt.is_file() and probe_ok:
        reg = None
        if os.name == "nt" and str(ms_root) not in _LOADED_CACHE_ROOTS:
            reg = ensure_windows_user_fonts_registered(cache_dir=cache_dir)
            _LOADED_CACHE_ROOTS.add(str(ms_root))
        return {"status": "ready_cached", "register": reg}

    if os.environ.get("OPENPPT_OFFLINE", "").strip() == "1":
        reg = ensure_windows_user_fonts_registered(cache_dir=cache_dir)
        return {"status": "offline_local_only", "register": reg}

    ver = verify_font_pack(cache_dir=cache_dir, check_all=False)
    if ver["complete"]:
        if os.name == "nt" and str(ms_root) not in _LOADED_CACHE_ROOTS:
            ensure_windows_user_fonts_registered(cache_dir=cache_dir)
            _LOADED_CACHE_ROOTS.add(str(ms_root))
        return {"status": "verified_ready", "verification": ver}

    synced = sync_public_vault_fonts(cache_dir=cache_dir, all_fonts=True)
    _LOADED_CACHE_ROOTS.add(str(ms_root))
    return {"status": "auto_synced", "count": len(synced)}
