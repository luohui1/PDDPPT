"""External visual sourcing: real academic paper figure/table/digest extraction (arXiv/PDF) and open-access web image fetching."""
from __future__ import annotations

import html
import io
import json
from pathlib import Path
import re
from typing import Any
from urllib.parse import urljoin

import fitz
import httpx
import numpy as np
from PIL import Image

from .visual_constraints import compute_dhash_64, hamming_distance_64

_HTTP_HEADERS = {
    "User-Agent": "PDDPPTX-AssetSourcer/1.0 (https://github.com/luohui1/openppt; academic research presentation builder)"
}
_ARXIV_ID_RE = re.compile(r"(?:arxiv[:/\s]*|abs/|pdf/|html/)?(\d{4}\.\d{4,5}(?:v\d+)?)\b", re.IGNORECASE)
_FIG_CAP_RE = re.compile(r"^\s*(?:Figure|Fig\.?|图)\s*(\d+|[IVX]+)\b\s*[:.\-—]?\s*(.*)", re.IGNORECASE | re.DOTALL)
_TBL_CAP_RE = re.compile(r"^\s*(?:Table|Tab\.?|表)\s*(\d+|[IVX]+)\b\s*[:.\-—]?\s*(.*)", re.IGNORECASE | re.DOTALL)


def _clean_ws(text: str) -> str:
    s = re.sub(r"[\u00b7\u30fb]+", " ", text or "")
    return re.sub(r"\s+", " ", s).strip()


def _trim_white_margin(im: Image.Image, pad_px: int = 16) -> Image.Image:
    rgb = np.asarray(im.convert("RGB"), dtype=np.uint8)
    non_white = (rgb[..., 0] < 246) | (rgb[..., 1] < 246) | (rgb[..., 2] < 246)
    if not non_white.any():
        return im
    ys, xs = np.where(non_white)
    h, w = rgb.shape[:2]
    x0 = max(0, int(xs.min()) - pad_px)
    y0 = max(0, int(ys.min()) - pad_px)
    x1 = min(w, int(xs.max()) + 1 + pad_px)
    y1 = min(h, int(ys.max()) + 1 + pad_px)
    if (x1 - x0) < 64 or (y1 - y0) < 64:
        return im
    return im.crop((x0, y0, x1, y1))


def _fetch_arxiv_metadata(arxiv_id: str, client: httpx.Client) -> dict[str, Any]:
    meta: dict[str, Any] = {"arxiv_id": arxiv_id, "title": "", "authors": [], "abstract": "", "published": ""}
    try:
        resp = client.get(f"https://export.arxiv.org/api/query?id_list={arxiv_id}", timeout=20.0)
        if resp.status_code == 200:
            xml = resp.text
            entries = re.findall(r"<entry>(.*?)</entry>", xml, re.DOTALL)
            if entries:
                ent = entries[0]
                t_m = re.search(r"<title>(.*?)</title>", ent, re.DOTALL)
                s_m = re.search(r"<summary>(.*?)</summary>", ent, re.DOTALL)
                p_m = re.search(r"<published>(.*?)</published>", ent, re.DOTALL)
                authors = [_clean_ws(html.unescape(a)) for a in re.findall(r"<name>(.*?)</name>", ent, re.DOTALL)]
                if t_m:
                    meta["title"] = _clean_ws(html.unescape(t_m.group(1)))
                if s_m:
                    meta["abstract"] = _clean_ws(html.unescape(s_m.group(1)))
                if p_m:
                    meta["published"] = _clean_ws(p_m.group(1))[:10]
                meta["authors"] = authors[:10]
    except Exception:
        pass
    return meta


def _try_extract_arxiv_html(
    arxiv_id: str,
    out_dir: Path,
    client: httpx.Client,
    max_figs: int,
) -> tuple[list[dict[str, Any]], list[str]]:
    """Try extracting clean pre-rendered PNG figures + HTML table summaries from official `arxiv.org/html/<id>`."""
    figs: list[dict[str, Any]] = []
    tables_txt: list[str] = []
    base_url = f"https://arxiv.org/html/{arxiv_id}/"
    try:
        r = client.get(base_url, follow_redirects=True, timeout=22.0)
        if r.status_code != 200 or "ltx_figure" not in r.text:
            return [], []
        page_html = r.text
        final_base = str(r.url)
        if not final_base.endswith("/"):
            final_base += "/"

        for tb_m in re.finditer(r"<figure[^>]*class=\"[^\"]*ltx_table[^\"]*\"[^>]*>(.*?)</figure>", page_html, re.DOTALL):
            tb_raw = re.sub(r"</?(?:tr|p|caption|th|td)[^>]*>", " | ", tb_m.group(1))
            tb_clean = _clean_ws(html.unescape(re.sub(r"<[^>]+>", " ", tb_raw)))
            if len(tb_clean) >= 30:
                tables_txt.append(tb_clean[:650])
            if len(tables_txt) >= 6:
                break

        seen_hashes: list[int] = []
        for fg_m in re.finditer(r"<figure[^>]*class=\"[^\"]*ltx_figure[^\"]*\"[^>]*>(.*?)</figure>", page_html, re.DOTALL):
            if len(figs) >= max_figs:
                break
            fg_body = fg_m.group(1)
            # Skip nested subfigures if parent already carries combined image; pick largest non-icon image in figure
            img_srcs = re.findall(r"<img[^>]+src=\"([^\"]+)\"", fg_body)
            if not img_srcs:
                continue
            cap_m = re.search(r"<figcaption[^>]*>(.*?)</figcaption>", fg_body, re.DOTALL)
            cap_txt = _clean_ws(html.unescape(re.sub(r"<[^>]+>", " ", cap_m.group(1)))) if cap_m else ""

            best_im: Image.Image | None = None
            for rel_src in img_srcs[:4]:
                if rel_src.startswith("data:"):
                    continue
                img_url = urljoin(final_base, html.unescape(rel_src))
                try:
                    ir = client.get(img_url, follow_redirects=True, timeout=18.0)
                    if ir.status_code != 200:
                        continue
                    im = Image.open(io.BytesIO(ir.content))
                    im.load()
                    if min(im.size) < 180:
                        continue
                    if best_im is None or (im.size[0] * im.size[1]) > (best_im.size[0] * best_im.size[1]):
                        best_im = im.copy()
                except Exception:
                    continue
            if best_im is None:
                continue
            if best_im.mode in ("RGBA", "LA", "P"):
                bg = Image.new("RGB", best_im.size, (255, 255, 255))
                rgba = best_im.convert("RGBA")
                bg.paste(rgba, mask=rgba.split()[3])
                best_im = bg
            else:
                best_im = best_im.convert("RGB")
            best_im = _trim_white_margin(best_im, pad_px=14)
            arr_g = np.asarray(best_im.convert("L"), dtype=np.float32)
            if min(best_im.size) < 180 or float(arr_g.std()) < 5.0:
                continue
            dh = compute_dhash_64(best_im)
            if any(hamming_distance_64(dh, sh) <= 4 for sh in seen_hashes):
                continue
            seen_hashes.append(dh)
            idx = len(figs) + 1
            out_p = out_dir / f"fig_{idx:02d}.png"
            best_im.save(out_p, format="PNG", optimize=True)
            figs.append({
                "fig_idx": idx,
                "label": f"Figure {idx}",
                "page": 0,
                "path": str(out_p.resolve()),
                "size_px": [best_im.width, best_im.height],
                "aspect_ratio": round(best_im.width / max(1.0, float(best_im.height)), 3),
                "caption": cap_txt[:360],
                "source": "arxiv_html",
            })
    except Exception:
        return figs, tables_txt
    return figs, tables_txt


def _extract_pdf_figures_and_text(
    pdf_path: Path,
    out_dir: Path,
    max_figs: int,
    start_idx: int = 1,
) -> tuple[dict[str, Any], list[dict[str, Any]], list[str]]:
    """Render 300-DPI tight crops of vector+raster figures above/below `Figure N` captions via PyMuPDF."""
    doc = fitz.open(str(pdf_path))
    pdf_info: dict[str, Any] = {"page_count": len(doc), "title": "", "abstract": "", "sections_preview": []}
    figs: list[dict[str, Any]] = []
    tables_txt: list[str] = []
    seen_hashes: list[int] = []

    if len(doc) > 0:
        p0_blocks = sorted(doc[0].get_text("blocks"), key=lambda b: (b[1], b[0]))
        p0_texts = [_clean_ws(b[4]) for b in p0_blocks if int(b[6]) == 0 and len(_clean_ws(b[4])) >= 4]
        if p0_texts:
            pdf_info["title"] = p0_texts[0][:200]
        full_p01 = "\n".join(doc[i].get_text("text") for i in range(min(2, len(doc))))
        abs_m = re.search(r"(?:Abstract|摘\s*要)\s*[:.\-—]?\s*(.{80,1800}?)(?:\n\s*(?:1\.?\s+Introduction|I\.\s+INTRODUCTION|关键词|Keywords)|\Z)", full_p01, re.IGNORECASE | re.DOTALL)
        if abs_m:
            pdf_info["abstract"] = _clean_ws(abs_m.group(1))[:1400]
        elif len(p0_texts) >= 2:
            pdf_info["abstract"] = " ".join(p0_texts[1:5])[:1200]

    for p_no in range(len(doc)):
        page = doc[p_no]
        pw, ph = float(page.rect.width), float(page.rect.height)
        raw_blocks = [b for b in page.get_text("blocks") if int(b[6]) == 0 and _clean_ws(b[4])]
        raw_blocks.sort(key=lambda b: (b[1], b[0]))

        for bi, blk in enumerate(raw_blocks):
            txt = _clean_ws(blk[4])
            tb_m = _TBL_CAP_RE.match(txt)
            if tb_m and len(tables_txt) < 8:
                near = [txt]
                for nb in raw_blocks[max(0, bi - 1): min(len(raw_blocks), bi + 6)]:
                    nt = _clean_ws(nb[4])
                    if nt != txt and len(nt) <= 260 and any(ch.isdigit() for ch in nt):
                        near.append(nt)
                tables_txt.append(" | ".join(near)[:650])
            if len(pdf_info["sections_preview"]) < 10 and re.match(r"^(?:\d+(?:\.\d+)?|[IVX]+\.)\s+[A-Z\u4e00-\u9fff]", txt) and len(txt) <= 120:
                nxt = _clean_ws(raw_blocks[bi + 1][4])[:260] if (bi + 1) < len(raw_blocks) else ""
                pdf_info["sections_preview"].append(f"{txt}: {nxt}")

        if len(figs) + (start_idx - 1) >= max_figs:
            continue

        # Collect vector + image primitives on this page
        prim_rects: list[fitz.Rect] = []
        for dr in page.get_drawings():
            rc = dr.get("rect")
            if rc is None:
                continue
            r = fitz.Rect(rc)
            if r.width <= 1.0 and r.height <= 1.0:
                continue
            if r.width >= pw * 0.94 and r.height >= ph * 0.92:
                continue
            if (r.y1 < 38.0 or r.y0 > ph - 38.0) and r.height < 14.0:
                continue
            prim_rects.append(r)
        for im_info in page.get_image_info():
            bb = im_info.get("bbox")
            if bb:
                r = fitz.Rect(bb)
                if r.width >= 24.0 and r.height >= 24.0 and not (r.width >= pw * 0.95 and r.height >= ph * 0.95):
                    prim_rects.append(r)

        cap_blocks = []
        for blk in raw_blocks:
            txt = _clean_ws(blk[4])
            m = _FIG_CAP_RE.match(txt)
            if m and blk[1] > 45.0:
                cap_blocks.append((fitz.Rect(blk[:4]), m.group(1), txt))

        for cap_rc, fig_num_s, cap_full in cap_blocks:
            if len(figs) + (start_idx - 1) >= max_figs:
                break
            is_wide = cap_rc.width >= pw * 0.54 or (cap_rc.x0 < pw * 0.42 and cap_rc.x1 > pw * 0.58)
            if is_wide:
                col_x0, col_x1 = 18.0, pw - 18.0
            elif (cap_rc.x0 + cap_rc.x1) * 0.5 < pw * 0.5:
                col_x0, col_x1 = 14.0, pw * 0.53
            else:
                col_x0, col_x1 = pw * 0.47, pw - 14.0

            # Find ceiling above caption (nearest long body paragraph or earlier caption in same horizontal span)
            ceil_y = 34.0
            for blk in raw_blocks:
                b_rc = fitz.Rect(blk[:4])
                if b_rc.y1 >= cap_rc.y0 - 2.0:
                    continue
                x_ov = min(col_x1, b_rc.x1) - max(col_x0, b_rc.x0)
                if x_ov < 30.0:
                    continue
                b_txt = _clean_ws(blk[4])
                is_other_cap = bool(_FIG_CAP_RE.match(b_txt) or _TBL_CAP_RE.match(b_txt))
                is_long_prose = len(b_txt) >= 135 and b_rc.width >= (col_x1 - col_x0) * 0.62
                if is_other_cap or is_long_prose:
                    ceil_y = max(ceil_y, b_rc.y1 + 3.0)

            cand_prims = [
                r for r in prim_rects
                if r.y1 <= cap_rc.y0 + 3.0
                and r.y0 >= ceil_y - 4.0
                and (min(col_x1, r.x1) - max(col_x0, r.x0)) >= min(12.0, r.width * 0.4)
            ]
            if not cand_prims:
                # Fallback: check below caption for top-captioned figures
                floor_y = ph - 36.0
                for blk in raw_blocks:
                    b_rc = fitz.Rect(blk[:4])
                    if b_rc.y0 <= cap_rc.y1 + 2.0:
                        continue
                    x_ov = min(col_x1, b_rc.x1) - max(col_x0, b_rc.x0)
                    b_txt = _clean_ws(blk[4])
                    if x_ov >= 30.0 and (len(b_txt) >= 135 or _FIG_CAP_RE.match(b_txt)):
                        floor_y = min(floor_y, b_rc.y0 - 3.0)
                cand_prims = [
                    r for r in prim_rects
                    if r.y0 >= cap_rc.y1 - 2.0
                    and r.y1 <= floor_y + 4.0
                    and (min(col_x1, r.x1) - max(col_x0, r.x0)) >= min(12.0, r.width * 0.4)
                ]
            if not cand_prims:
                continue

            u_rc = fitz.Rect(cand_prims[0])
            for r in cand_prims[1:]:
                u_rc.include_rect(r)

            # Include short figure axis/panel labels adjacent to union rect
            for blk in raw_blocks:
                b_rc = fitz.Rect(blk[:4])
                b_txt = _clean_ws(blk[4])
                if len(b_txt) <= 90 and not _FIG_CAP_RE.match(b_txt) and not _TBL_CAP_RE.match(b_txt):
                    if (
                        b_rc.x0 >= col_x0 - 6.0
                        and b_rc.x1 <= col_x1 + 6.0
                        and b_rc.y0 >= max(ceil_y, u_rc.y0 - 22.0)
                        and b_rc.y1 <= min(cap_rc.y0 - 1.0, u_rc.y1 + 22.0)
                    ):
                        u_rc.include_rect(b_rc)

            if u_rc.width < 70.0 or u_rc.height < 48.0:
                continue
            clip_rc = fitz.Rect(
                max(6.0, u_rc.x0 - 6.0),
                max(6.0, u_rc.y0 - 6.0),
                min(pw - 6.0, u_rc.x1 + 6.0),
                min(ph - 6.0, u_rc.y1 + 6.0),
            )
            pix = page.get_pixmap(matrix=fitz.Matrix(300.0 / 72.0, 300.0 / 72.0), clip=clip_rc, alpha=False)
            im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            im = _trim_white_margin(im, pad_px=16)
            arr_g = np.asarray(im.convert("L"), dtype=np.float32)
            if min(im.size) < 180 or float(arr_g.std()) < 5.0:
                continue
            dh = compute_dhash_64(im)
            if any(hamming_distance_64(dh, sh) <= 4 for sh in seen_hashes):
                continue
            seen_hashes.append(dh)
            f_idx = start_idx + len(figs)
            out_p = out_dir / f"fig_{f_idx:02d}_p{p_no + 1}.png"
            im.save(out_p, format="PNG", optimize=True)
            figs.append({
                "fig_idx": f_idx,
                "label": f"Figure {fig_num_s}",
                "page": p_no + 1,
                "path": str(out_p.resolve()),
                "size_px": [im.width, im.height],
                "aspect_ratio": round(im.width / max(1.0, float(im.height)), 3),
                "caption": cap_full[:360],
                "source": "pdf_300dpi_crop",
            })

    doc.close()
    return pdf_info, figs, tables_txt


def extract_paper_figures(
    source: str,
    out_dir: str | Path,
    *,
    max_figs: int = 10,
) -> dict[str, Any]:
    """Extract high-res figures, captions, tables preview, and paper digest from an arXiv ID, PDF URL, or local PDF."""
    dest = Path(out_dir).resolve()
    dest.mkdir(parents=True, exist_ok=True)
    src_str = str(source).strip()

    local_p = Path(src_str)
    arxiv_id = ""
    if not local_p.is_file():
        m = _ARXIV_ID_RE.search(src_str)
        if m:
            arxiv_id = m.group(1)

    meta: dict[str, Any] = {"source": src_str, "arxiv_id": arxiv_id, "title": "", "authors": [], "published": "", "abstract": ""}
    figs: list[dict[str, Any]] = []
    tables_txt: list[str] = []
    sections_prev: list[str] = []

    with httpx.Client(headers=_HTTP_HEADERS, follow_redirects=True, timeout=35.0) as client:
        if arxiv_id:
            arx_meta = _fetch_arxiv_metadata(arxiv_id, client)
            meta.update({k: v for k, v in arx_meta.items() if v})
            html_figs, html_tbls = _try_extract_arxiv_html(arxiv_id, dest, client, max_figs=max_figs)
            figs.extend(html_figs)
            tables_txt.extend(html_tbls)

            if len(figs) < 2 or not tables_txt:
                pdf_dl = dest / f"arxiv_{arxiv_id.replace('.', '_')}.pdf"
                if not pdf_dl.is_file():
                    pr = client.get(f"https://arxiv.org/pdf/{arxiv_id}.pdf", timeout=45.0)
                    pr.raise_for_status()
                    pdf_dl.write_bytes(pr.content)
                local_p = pdf_dl
        elif src_str.lower().startswith(("http://", "https://")):
            pdf_dl = dest / "downloaded_paper.pdf"
            pr = client.get(src_str, timeout=45.0)
            pr.raise_for_status()
            pdf_dl.write_bytes(pr.content)
            local_p = pdf_dl

    if local_p.is_file():
        pdf_info, pdf_figs, pdf_tbls = _extract_pdf_figures_and_text(
            local_p,
            dest,
            max_figs=max_figs,
            start_idx=len(figs) + 1,
        )
        if not meta["title"]:
            meta["title"] = pdf_info.get("title", "")
        if not meta["abstract"]:
            meta["abstract"] = pdf_info.get("abstract", "")
        sections_prev = pdf_info.get("sections_preview", [])
        if not figs:
            figs = pdf_figs
        if not tables_txt:
            tables_txt = pdf_tbls

    digest = {
        **meta,
        "figures_count": len(figs),
        "figures": figs,
        "tables_preview": tables_txt[:8],
        "sections_preview": sections_prev[:10],
        "out_dir": str(dest),
    }
    (dest / "paper_digest.json").write_text(json.dumps(digest, ensure_ascii=False, indent=2), encoding="utf-8")
    return digest


def _adapt_image_for_dark_stage(im: Image.Image) -> Image.Image:
    """Ensure fetched web photos never carry stark white studio borders on dark 3D flagship stages."""
    rgba = np.asarray(im.convert("RGBA"), dtype=np.float32)
    h, w = rgba.shape[:2]
    bh, bw = max(1, int(h * 0.10)), max(1, int(w * 0.10))
    bmask = np.zeros((h, w), dtype=bool)
    bmask[:bh, :] = True
    bmask[-bh:, :] = True
    bmask[:, :bw] = True
    bmask[:, -bw:] = True
    bpx = rgba[bmask]
    white_frac = float(((bpx[:, 0] > 228) & (bpx[:, 1] > 228) & (bpx[:, 2] > 228)).mean())
    if white_frac <= 0.45:
        return im.convert("RGB")
    # Soft radial dark-navy vignette framing so white-bordered diagrams/photos blend cleanly on dark 3D cards
    yy = np.linspace(-1.0, 1.0, h, dtype=np.float32)[:, None]
    xx = np.linspace(-1.0, 1.0, w, dtype=np.float32)[None, :]
    rad = np.sqrt(xx * xx + yy * yy)
    vig = np.clip((rad - 0.62) / 0.72, 0.0, 0.82)[..., None]
    navy = np.array([8.0, 22.0, 46.0], dtype=np.float32)
    out_rgb = np.clip(rgba[..., :3] * (1.0 - vig) + navy * vig, 0.0, 255.0).astype(np.uint8)
    return Image.fromarray(out_rgb, mode="RGB")


def fetch_external_images(
    query: str,
    out_dir: str | Path,
    *,
    limit: int = 4,
    dark_stage: bool = False,
) -> dict[str, Any]:
    """Fetch open-access high-resolution images from Wikimedia Commons matching `query`."""
    dest = Path(out_dir).resolve()
    dest.mkdir(parents=True, exist_ok=True)
    q_clean = _clean_ws(query)
    saved: list[dict[str, Any]] = []
    seen_hashes: list[int] = []

    words = [w for w in re.split(r"[\s,;/|]+", q_clean) if len(w) >= 2]
    candidate_queries = [f"{q_clean} filetype:bitmap"]
    if len(words) >= 3:
        candidate_queries.append(f"{' '.join(words[:2])} filetype:bitmap")
        candidate_queries.append(f"{' OR '.join(words[:3])} filetype:bitmap")
    elif len(words) == 2:
        candidate_queries.append(f"{words[0]} OR {words[1]} filetype:bitmap")

    with httpx.Client(headers=_HTTP_HEADERS, follow_redirects=True, timeout=25.0) as client:
        for gsr_q in candidate_queries:
            if len(saved) >= limit:
                break
            params = {
                "action": "query",
                "format": "json",
                "generator": "search",
                "gsrnamespace": "6",
                "gsrsearch": gsr_q,
                "gsrlimit": str(max(16, limit * 5)),
                "prop": "imageinfo",
                "iiprop": "url|size|mime",
                "iiurlwidth": "1440",
            }
            resp = client.get("https://commons.wikimedia.org/w/api.php", params=params)
            resp.raise_for_status()
            pages = ((resp.json().get("query") or {}).get("pages") or {}).values()
            for pg in pages:
                if len(saved) >= limit:
                    break
                title = str(pg.get("title") or "").replace("File:", "").strip()
                low_t = title.lower()
                if any(bad in low_t for bad in ("logo", "icon", "flag", "map_of", "signature", "coat_of_arms", ".djvu", ".tif", ".pdf")):
                    continue
                iinfo = (pg.get("imageinfo") or [{}])[0]
                mime = str(iinfo.get("mime") or "")
                if mime not in ("image/jpeg", "image/png", "image/webp"):
                    continue
                w = int(iinfo.get("thumbwidth") or iinfo.get("width") or 0)
                h = int(iinfo.get("thumbheight") or iinfo.get("height") or 0)
                if w < 520 or h < 340:
                    continue
                ar = w / max(1.0, float(h))
                if not (0.48 <= ar <= 2.85):
                    continue
                dl_url = str(iinfo.get("thumburl") or iinfo.get("url") or "")
                if not dl_url:
                    continue
                try:
                    ir = client.get(dl_url, timeout=20.0)
                    if ir.status_code != 200:
                        continue
                    im = Image.open(io.BytesIO(ir.content))
                    im.load()
                    if im.mode in ("RGBA", "LA", "P"):
                        bg_col = (8, 22, 46) if dark_stage else (255, 255, 255)
                        bg = Image.new("RGB", im.size, bg_col)
                        rgba = im.convert("RGBA")
                        bg.paste(rgba, mask=rgba.split()[3])
                        im = bg
                    else:
                        im = im.convert("RGB")
                    if dark_stage:
                        im = _adapt_image_for_dark_stage(im)
                    arr_g = np.asarray(im.convert("L"), dtype=np.float32)
                    if min(im.size) < 320 or float(arr_g.std()) < 8.0:
                        continue
                    dh = compute_dhash_64(im)
                    if any(hamming_distance_64(dh, sh) <= 4 for sh in seen_hashes):
                        continue
                    seen_hashes.append(dh)
                    idx = len(saved) + 1
                    out_p = dest / f"ext_{idx:02d}.jpg"
                    im.save(out_p, format="JPEG", quality=92, optimize=True)
                    saved.append({
                        "idx": idx,
                        "title": title[:140],
                        "path": str(out_p.resolve()),
                        "size_px": [im.width, im.height],
                        "aspect_ratio": round(im.width / max(1.0, float(im.height)), 3),
                    })
                except Exception:
                    continue

    manifest = {"query": q_clean, "count": len(saved), "images": saved, "out_dir": str(dest)}
    (dest / "images_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest
