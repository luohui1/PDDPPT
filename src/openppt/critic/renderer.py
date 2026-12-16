"""Ground-truth slide rendering via Microsoft PowerPoint COM (Windows) or LibreOffice + PyMuPDF."""
from __future__ import annotations

import json
import os
from pathlib import Path
import shutil
import subprocess
import tempfile

from ..errors import OpenPPTError
from ..vault.fonts import ensure_windows_user_fonts_registered

_PS_SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "export_pptx_com.ps1"


def render_pptx_to_pngs(
    pptx_path: Path,
    out_dir: Path,
    *,
    pages: list[int] | None = None,
    prefer_powerpoint: bool = True,
) -> dict:
    """Render ``pptx_path`` into 1920x1080 PNG images in ``out_dir``."""
    src = Path(pptx_path).resolve()
    dst = Path(out_dir).resolve()
    if not src.is_file():
        raise OpenPPTError("PPTX_NOT_FOUND", f"PPTX file not found: {src}")
    dst.mkdir(parents=True, exist_ok=True)
    for old_png in dst.glob("slide_*.png"):
        old_png.unlink()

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
                    timeout=120,
                )
                if proc.returncode == 0 and proc.stdout.strip():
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
                            return {
                                "backend": "powerpoint_com",
                                "status": "ok",
                                "total_slides": item.get("total_slides", 0),
                                "pngs": copied,
                            }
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
            return {
                "backend": "libreoffice_pymupdf",
                "status": "ok",
                "total_slides": len(doc),
                "pngs": exported,
            }

    raise OpenPPTError("RENDERER_UNAVAILABLE", "Neither PowerPoint COM nor LibreOffice is available")
