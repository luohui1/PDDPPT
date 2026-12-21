"""Ground-truth slide rendering via Microsoft PowerPoint COM (Windows) or LibreOffice + PyMuPDF."""
from __future__ import annotations

from contextlib import contextmanager
import json
import math
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import time
from typing import Iterator, Sequence

from PIL import Image, ImageDraw, ImageFont

from ..errors import OpenPPTError
from ..vault.fonts import ensure_windows_user_fonts_registered

_PS_SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "export_pptx_com.ps1"
_SLIDE_NUM_RE = re.compile(r"slide_(\d+)\.png$", re.IGNORECASE)


def _load_badge_font(size: int = 18) -> ImageFont.ImageFont | ImageFont.FreeTypeFont:
    for candidate in ("segoeuib.ttf", "arialbd.ttf", "DejaVuSans-Bold.ttf"):
        try:
            return ImageFont.truetype(candidate, size=size)
        except OSError:
            continue
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def _parse_slide_index(path: Path, fallback_idx: int) -> int:
    m = _SLIDE_NUM_RE.search(path.name)
    return int(m.group(1)) if m else fallback_idx


def build_contact_sheet(
    png_paths: Sequence[str | Path],
    out_path: str | Path,
    *,
    cols: int = 3,
    thumb_width: int = 560,
) -> str:
    """Arrange rendered slide PNGs into a dark-slate contact-sheet grid with S01..SNN badges."""
    out_p = Path(out_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    paths = [Path(p) for p in png_paths if Path(p).is_file()]
    cols = max(1, int(cols))
    tw = max(64, int(thumb_width))

    bg_rgb = (30, 41, 59)       # #1E293B dark-slate canvas
    border_rgb = (100, 116, 139)  # #64748B 2px border
    pill_bg = (15, 23, 42)      # #0F172A badge fill
    pill_outline = (148, 163, 184)  # #94A3B8 subtle outline
    pill_fg = (248, 250, 252)   # #F8FAFC text

    if not paths:
        th = round(tw * 9 / 16)
        Image.new("RGB", (tw + 48, th + 48), bg_rgb).save(out_p, format="PNG")
        return str(out_p)

    with Image.open(paths[0]) as first_im:
        fw, fh = first_im.size
    th = max(36, round(tw * fh / max(1, fw)))

    pad = 24
    border = 2
    hdr_h = 34
    cell_w = tw + border * 2
    cell_h = hdr_h + th + border * 2
    grid_cols = min(cols, len(paths)) if len(paths) < cols else cols
    rows = max(1, math.ceil(len(paths) / grid_cols))

    canvas_w = pad + grid_cols * (cell_w + pad)
    canvas_h = pad + rows * (cell_h + pad)
    canvas = Image.new("RGB", (canvas_w, canvas_h), bg_rgb)
    draw = ImageDraw.Draw(canvas)
    font = _load_badge_font(max(13, round(tw * 0.027)))

    for idx, png_p in enumerate(paths, start=1):
        r_idx = (idx - 1) // grid_cols
        c_idx = (idx - 1) % grid_cols
        cx = pad + c_idx * (cell_w + pad)
        cy = pad + r_idx * (cell_h + pad)

        draw.rounded_rectangle((cx, cy, cx + cell_w - 1, cy + cell_h - 1), radius=8, fill=pill_bg, outline=border_rgb, width=border)
        s_num = _parse_slide_index(png_p, idx)
        label = f"S{s_num:02d}"
        bbox = draw.textbbox((0, 0), label, font=font)
        draw.text((cx + 12 - bbox[0], cy + (hdr_h - (bbox[3] - bbox[1])) // 2 - bbox[1]), label, fill=pill_fg, font=font)

        with Image.open(png_p) as im:
            rgb = im.convert("RGB")
            if rgb.size != (tw, th):
                rgb = rgb.resize((tw, th), Image.Resampling.LANCZOS)
            canvas.paste(rgb, (cx + border, cy + hdr_h))

    canvas.save(out_p, format="PNG")
    return str(out_p)


def _finalize_render_result(
    backend: str,
    total_slides: int,
    exported_pngs: list[str],
    dst: Path,
    write_overview: bool,
    risk_slides: Sequence[int] | None,
) -> dict:
    slide_pngs: dict[str, str] = {}
    for idx, p_str in enumerate(exported_pngs, start=1):
        s_num = _parse_slide_index(Path(p_str), idx)
        slide_pngs[str(s_num)] = p_str

    overview_png: str | None = None
    if write_overview and exported_pngs:
        overview_png = build_contact_sheet(exported_pngs, dst / "overview_grid.png")

    risk_slide_pngs: dict[str, str] = {}
    if risk_slides:
        for s_idx in risk_slides:
            key = str(int(s_idx))
            if key in slide_pngs:
                risk_slide_pngs[key] = slide_pngs[key]

    return {
        "backend": backend,
        "status": "ok",
        "total_slides": total_slides,
        "pngs": exported_pngs,
        "slide_pngs": slide_pngs,
        "overview_png": overview_png,
        "risk_slide_pngs": risk_slide_pngs,
    }


@contextmanager
def _windows_powerpoint_com_lock(timeout_sec: float = 180.0) -> Iterator[None]:
    """Serialize PowerPoint COM export across parallel processes on Windows so RPC calls never collide."""
    if os.name != "nt":
        yield
        return
    import msvcrt

    lock_path = Path(tempfile.gettempdir()) / "openppt_powerpoint_com.lock"
    fh = open(lock_path, "a+b")
    acquired = False
    deadline = time.monotonic() + timeout_sec
    try:
        while True:
            try:
                fh.seek(0)
                msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
                acquired = True
                break
            except OSError:
                if time.monotonic() >= deadline:
                    break
                time.sleep(0.4)
        yield
    finally:
        if acquired:
            try:
                fh.seek(0)
                msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 1)
            except OSError:
                pass
        fh.close()


def render_pptx_to_pngs(
    pptx_path: Path,
    out_dir: Path,
    *,
    pages: list[int] | None = None,
    prefer_powerpoint: bool = True,
    write_overview: bool = True,
    risk_slides: Sequence[int] | None = None,
) -> dict:
    """Render ``pptx_path`` into 1920x1080 PNG images in ``out_dir``, plus optional contact-sheet overview."""
    src = Path(pptx_path).resolve()
    dst = Path(out_dir).resolve()
    if not src.is_file():
        raise OpenPPTError("PPTX_NOT_FOUND", f"PPTX file not found: {src}")
    dst.mkdir(parents=True, exist_ok=True)
    for old_png in dst.glob("slide_*.png"):
        old_png.unlink()
    (dst / "overview_grid.png").unlink(missing_ok=True)

    if prefer_powerpoint and os.name == "nt" and _PS_SCRIPT.is_file():
        try:
            ensure_windows_user_fonts_registered()
        except Exception:
            pass
        ps_exe = shutil.which("pwsh") or "powershell"
        with tempfile.TemporaryDirectory(prefix="openppt_render_") as tmpd:
            tmp_root = Path(tmpd)
            ascii_pptx = tmp_root / "deck.pptx"
            ascii_out = tmp_root / "pngs"
            ascii_out.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, ascii_pptx)

            job: dict[str, object] = {"input": str(ascii_pptx), "outdir": str(ascii_out)}
            if pages:
                job["pages"] = pages
            job_file = tmp_root / "jobs.json"
            job_file.write_text(json.dumps([job], ensure_ascii=True), encoding="utf-8")

            try:
                with _windows_powerpoint_com_lock():
                    proc = subprocess.run(
                        [
                            ps_exe,
                            "-NoProfile",
                            "-ExecutionPolicy",
                            "Bypass",
                            "-File",
                            str(_PS_SCRIPT),
                            "-JobsJsonPath",
                            str(job_file),
                        ],
                        capture_output=True,
                        text=True,
                        encoding="utf-8",
                        errors="replace",  # a localized COM error must not leave stdout None (cp936 decode error)
                        timeout=150,
                    )
                if proc.returncode == 0 and (proc.stdout or "").strip():
                    raw = proc.stdout.strip()
                    idx_br = raw.find("{")
                    idx_arr = raw.find("[")
                    starts = [i for i in (idx_br, idx_arr) if i >= 0]
                    if starts:
                        parsed = json.loads(raw[min(starts) :])
                        item = parsed[0] if isinstance(parsed, list) else parsed
                        if item.get("status") == "ok":
                            copied: list[str] = []
                            for png in sorted(ascii_out.glob("slide_*.png")):
                                out_png = dst / png.name
                                shutil.copy2(png, out_png)
                                copied.append(str(out_png))
                            return _finalize_render_result(
                                "powerpoint_com",
                                int(item.get("total_slides", 0) or len(copied)),
                                copied,
                                dst,
                                write_overview,
                                risk_slides,
                            )
                        raise OpenPPTError("RENDER_COM_FAILED", str(item.get("error") or "COM export failed"))
            except subprocess.TimeoutExpired as exc:
                raise OpenPPTError("RENDER_TIMEOUT", "PowerPoint COM export timed out") from exc

    # Fallback: LibreOffice + PyMuPDF
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        with tempfile.TemporaryDirectory() as tmpd:
            tmp_profile = Path(tmpd) / "lo_profile"
            subprocess.run(
                [
                    soffice,
                    "--headless",
                    f"-env:UserInstallation={tmp_profile.as_uri()}",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    tmpd,
                    str(src),
                ],
                capture_output=True,
                timeout=120,
                check=True,
            )
            pdf_file = Path(tmpd) / f"{src.stem}.pdf"
            import fitz

            doc = fitz.open(str(pdf_file))
            exported = []
            for p_idx, page in enumerate(doc, start=1):
                if pages and p_idx not in pages:
                    continue
                pix = page.get_pixmap(matrix=fitz.Matrix(1920 / page.rect.width, 1080 / page.rect.height))
                out_png = dst / f"slide_{p_idx:03d}.png"
                pix.save(str(out_png))
                exported.append(str(out_png))
            return _finalize_render_result(
                "libreoffice_pymupdf",
                len(doc),
                exported,
                dst,
                write_overview,
                risk_slides,
            )

    raise OpenPPTError("RENDERER_UNAVAILABLE", "Neither PowerPoint COM nor LibreOffice is available")
