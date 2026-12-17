"""External visual sourcing: real academic paper figure/table/digest extraction (arXiv/PDF) and open-access web image fetching."""
from __future__ import annotations

import html
import io
import json
from pathlib import Path
import re
import time
from typing import Any
from urllib.parse import urljoin
import warnings

with warnings.catch_warnings():
    warnings.simplefilter("ignore")
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
import httpx
import numpy as np
from PIL import Image

from .visual_constraints import compute_dhash_64, hamming_distance_64

_HTTP_HEADERS = {
    "User-Agent": "OpenPPT/1.0 (https://github.com/luohui1/PDDPPT; open-access presentation asset sourcer) python-httpx"
}
_MID_DOT_RE = re.compile("[" + chr(0xB7) + chr(0x30FB) + "]+")
_ARXIV_ID_RE = re.compile(r"(?:arxiv[:/\s]*|abs/|pdf/|html/)?(\d{4}\.\d{4,5}(?:v\d+)?)\b", re.IGNORECASE)
_FIG_CAP_RE = re.compile(r"^\s*(?:Figure|Fig\.?|图)\s*(\d+|[IVX]+)\b\s*[:.\-—]?\s*(.*)", re.IGNORECASE | re.DOTALL)
_TBL_CAP_RE = re.compile(r"^\s*(?:Table|Tab\.?|表)\s*(\d+|[IVX]+)\b\s*[:.\-—]?\s*(.*)", re.IGNORECASE | re.DOTALL)
_REF_HEADING_RE = re.compile(
    r"^(?:(?:\d+(?:\.\d+)*|[IVX]+)\.?\s+)?(?:References?|Bibliography|Works\s+Cited|参\s*考\s*文\s*献)"
    r"(?:\s*$|(?=\s*[:.\-—]|\s*\[\d+\]|\s+\d+\.\s+[A-Z\u4e00-\u9fff]))",
    re.IGNORECASE,
)
_COMMONS_STOPWORDS = frozenset({
    "the", "and", "for", "with", "from", "into", "onto", "over", "under", "about",
    "between", "through", "during", "before", "after", "above", "below", "using",
    "based", "via", "towards", "toward", "study", "analysis", "method", "system",
    "systems", "model", "models", "high", "low", "new", "modern", "advanced",
    "smart", "intelligent", "photo", "image", "picture", "illustration", "diagram",
    "filetype", "bitmap",
})


def _clean_ws(text: str) -> str:
    s = _MID_DOT_RE.sub(" ", text or "")
    return re.sub(r"\s+", " ", s).strip()


def _trim_white_margin(im: Image.Image, pad_px: int = 16, bottom_pad_px: int | None = None) -> Image.Image:
    rgb = np.asarray(im.convert("RGB"), dtype=np.uint8)
    non_white = (rgb[..., 0] < 246) | (rgb[..., 1] < 246) | (rgb[..., 2] < 246)
    if not non_white.any():
        return im
    ys, xs = np.where(non_white)
    h, w = rgb.shape[:2]
    bot_pad = pad_px if bottom_pad_px is None else bottom_pad_px
    x0 = max(0, int(xs.min()) - pad_px)
    y0 = max(0, int(ys.min()) - pad_px)
    x1 = min(w, int(xs.max()) + 1 + pad_px)
    y1 = min(h, int(ys.max()) + 1 + bot_pad)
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

    reached_references = False
    for p_no in range(len(doc)):
        page = doc[p_no]
        pw, ph = float(page.rect.width), float(page.rect.height)
        raw_blocks = [b for b in page.get_text("blocks") if int(b[6]) == 0 and _clean_ws(b[4])]
        raw_blocks.sort(key=lambda b: (b[1], b[0]))

        for bi, blk in enumerate(raw_blocks):
            txt = _clean_ws(blk[4])
            if not reached_references and _REF_HEADING_RE.match(txt):
                reached_references = True
            tb_m = _TBL_CAP_RE.match(txt)
            if tb_m and len(tables_txt) < 8:
                near = [txt]
                for nb in raw_blocks[max(0, bi - 1): min(len(raw_blocks), bi + 6)]:
                    nt = _clean_ws(nb[4])
                    if nt != txt and len(nt) <= 260 and any(ch.isdigit() for ch in nt):
                        near.append(nt)
                tables_txt.append(" | ".join(near)[:650])
            if (
                not reached_references
                and len(pdf_info["sections_preview"]) < 10
                and re.match(r"^(?:\d+(?:\.\d+)*\.?|[IVX]+\.)\s+[A-Z\u4e00-\u9fff]", txt)
                and len(txt) <= 120
                and not re.search(r"\b(?:et\s+al\.|arXiv:\d|doi:|pp\.\s*\d|vol\.\s*\d)", txt, re.IGNORECASE)
            ):
                nxt = ""
                if (bi + 1) < len(raw_blocks):
                    cand_nxt = _clean_ws(raw_blocks[bi + 1][4])
                    if not _REF_HEADING_RE.match(cand_nxt):
                        nxt = cand_nxt[:260]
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
            is_bottom_captioned = u_rc.y1 <= cap_rc.y0 + 3.5
            max_label_y1 = (cap_rc.y0 - 0.5) if is_bottom_captioned else (u_rc.y1 + 28.0)
            for blk in raw_blocks:
                b_rc = fitz.Rect(blk[:4])
                b_txt = _clean_ws(blk[4])
                if len(b_txt) <= 130 and b_rc.height <= 30.0 and not _FIG_CAP_RE.match(b_txt) and not _TBL_CAP_RE.match(b_txt):
                    if (
                        b_rc.x0 >= col_x0 - 6.0
                        and b_rc.x1 <= col_x1 + 6.0
                        and b_rc.y0 >= max(ceil_y, u_rc.y0 - 22.0)
                        and b_rc.y1 <= min(max_label_y1, u_rc.y1 + 28.0)
                    ):
                        u_rc.include_rect(b_rc)

            if u_rc.width < 70.0 or u_rc.height < 48.0:
                continue
            # Add +10pt extra bottom padding (16pt total below u_rc.y1, clamped to page height and above bottom caption)
            # so multi-subplot bottom X-axis tick labels are never clipped tight.
            raw_bot_y = min(ph, u_rc.y1 + 16.0)
            if is_bottom_captioned and cap_rc.y0 > u_rc.y0 + 24.0:
                bot_y = min(ph, max(min(ph, u_rc.y1 + 10.0), min(raw_bot_y, cap_rc.y0 - 0.5)))
            else:
                bot_y = raw_bot_y
            clip_rc = fitz.Rect(
                max(4.0, u_rc.x0 - 6.0),
                max(4.0, u_rc.y0 - 6.0),
                min(pw - 4.0, u_rc.x1 + 6.0),
                bot_y,
            )
            pix = page.get_pixmap(matrix=fitz.Matrix(300.0 / 72.0, 300.0 / 72.0), clip=clip_rc, alpha=False)
            im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            im = _trim_white_margin(im, pad_px=16, bottom_pad_px=int(round(10.0 * 300.0 / 72.0)))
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


def _build_simplified_commons_queries(q_clean: str) -> list[str]:
    """Build primary query followed by 2-3 most specific/longest keyword fallback queries when >3 words yield 0 hits."""
    raw_words = [
        w.strip("\"'`")
        for w in re.split(r"[\s,;/|()\[\]{}:]+", q_clean)
        if len(w.strip("\"'`")) >= 2
    ]
    queries: list[str] = [f"{q_clean} filetype:bitmap"]
    seen_q = {queries[0].lower()}

    def _add_q(q_str: str) -> None:
        ql = q_str.lower()
        if ql not in seen_q:
            seen_q.add(ql)
            queries.append(q_str)

    specific: list[tuple[int, int, str]] = []
    seen_tok: set[str] = set()
    for idx, tok in enumerate(raw_words):
        low = tok.lower()
        if low in _COMMONS_STOPWORDS or low in seen_tok:
            continue
        seen_tok.add(low)
        cjk_n = sum(1 for ch in tok if "\u4e00" <= ch <= "\u9fff")
        spec_len = len(tok) + cjk_n
        specific.append((spec_len, -idx, tok))

    if not specific:
        specific = [(len(tok), -idx, tok) for idx, tok in enumerate(raw_words)]
    specific.sort(reverse=True)
    top_tokens = [t[2] for t in specific]

    if len(raw_words) > 3 or len(top_tokens) >= 3:
        if len(top_tokens) >= 3:
            _add_q(f"{' '.join(top_tokens[:3])} filetype:bitmap")
        if len(top_tokens) >= 2:
            _add_q(f"{' '.join(top_tokens[:2])} filetype:bitmap")
        if len(top_tokens) >= 3:
            _add_q(f"{' OR '.join(top_tokens[:3])} filetype:bitmap")
    elif len(top_tokens) == 2:
        _add_q(f"{top_tokens[0]} {top_tokens[1]} filetype:bitmap")
        _add_q(f"{top_tokens[0]} OR {top_tokens[1]} filetype:bitmap")
    return queries


def _http_get_with_429_backoff(
    client: httpx.Client,
    url: str,
    *,
    params: dict[str, str] | None = None,
    timeout: float = 25.0,
    max_retries: int = 2,
) -> httpx.Response:
    """Perform HTTP GET with brief exponential backoff on HTTP 429 rate-limit responses."""
    last_resp: httpx.Response | None = None
    for attempt in range(max_retries + 1):
        resp = client.get(url, params=params, timeout=timeout)
        last_resp = resp
        if resp.status_code != 429 or attempt >= max_retries:
            return resp
        ra = (resp.headers.get("Retry-After") or "").strip() if hasattr(resp, "headers") and resp.headers else ""
        try:
            delay = min(2.0, max(0.15, float(ra))) if ra else (0.25 * (2 ** attempt))
        except ValueError:
            delay = 0.25 * (2 ** attempt)
        time.sleep(delay)
    assert last_resp is not None
    return last_resp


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
    query_used = q_clean

    candidate_queries = _build_simplified_commons_queries(q_clean)

    with httpx.Client(headers=_HTTP_HEADERS, follow_redirects=True, timeout=25.0) as client:
        for q_idx, gsr_q in enumerate(candidate_queries):
            if len(saved) >= limit:
                break
            # Only fall back to simplified 2-3 keyword queries when preceding query produced 0 hits
            if q_idx > 0 and len(saved) > 0:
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
            resp = _http_get_with_429_backoff(client, "https://commons.wikimedia.org/w/api.php", params=params, timeout=25.0)
            if resp.status_code == 429:
                break
            resp.raise_for_status()
            pages = list(((resp.json().get("query") or {}).get("pages") or {}).values())
            if not pages:
                continue
            query_used = gsr_q.replace(" filetype:bitmap", "").strip()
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
                    ir = _http_get_with_429_backoff(client, dl_url, timeout=20.0)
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

    manifest = {"query": q_clean, "effective_query": query_used, "count": len(saved), "images": saved, "out_dir": str(dest)}
    (dest / "images_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest


def fetch_commons_images(
    query: str,
    out_dir: str | Path,
    *,
    limit: int = 4,
    dark_stage: bool = False,
) -> dict[str, Any]:
    """Alias for Wikimedia Commons image search with automatic simplified keyword fallback."""
    return fetch_external_images(query, out_dir, limit=limit, dark_stage=dark_stage)


def _knockout_exterior_white_to_rgba(im: Image.Image) -> Image.Image:
    """Convert exterior connected white/near-white background around a seal/logo to transparent RGBA while keeping interior whites opaque."""
    from collections import deque

    rgba = np.asarray(im.convert("RGBA"), dtype=np.uint8).copy()
    h, w = rgba.shape[:2]
    if h < 16 or w < 16:
        return Image.fromarray(rgba)
    alpha = rgba[..., 3]
    # If already cleanly transparent along edges, just trim
    border_a = np.concatenate([alpha[0, :], alpha[-1, :], alpha[:, 0], alpha[:, -1]])
    if float((border_a < 32).mean()) >= 0.65:
        return Image.fromarray(rgba)

    r, g, b = rgba[..., 0], rgba[..., 1], rgba[..., 2]
    near_white = (r >= 234) & (g >= 234) & (b >= 234) & (alpha >= 200)
    border_w = np.concatenate([near_white[0, :], near_white[-1, :], near_white[:, 0], near_white[:, -1]])
    if float(border_w.mean()) < 0.60:
        return Image.fromarray(rgba)

    visited = np.zeros((h, w), dtype=bool)
    q: deque[tuple[int, int]] = deque()
    for x in range(w):
        if near_white[0, x]:
            visited[0, x] = True
            q.append((0, x))
        if near_white[h - 1, x] and not visited[h - 1, x]:
            visited[h - 1, x] = True
            q.append((h - 1, x))
    for y in range(h):
        if near_white[y, 0] and not visited[y, 0]:
            visited[y, 0] = True
            q.append((y, 0))
        if near_white[y, w - 1] and not visited[y, w - 1]:
            visited[y, w - 1] = True
            q.append((y, w - 1))

    while q:
        cy, cx = q.popleft()
        for ny, nx in ((cy - 1, cx), (cy + 1, cx), (cy, cx - 1), (cy, cx + 1)):
            if 0 <= ny < h and 0 <= nx < w and not visited[ny, nx] and near_white[ny, nx]:
                visited[ny, nx] = True
                q.append((ny, nx))

    rgba[visited, 3] = 0
    return Image.fromarray(rgba)


def _trim_transparent_rgba(im: Image.Image, pad_px: int = 12) -> Image.Image:
    rgba = np.asarray(im.convert("RGBA"), dtype=np.uint8)
    ys, xs = np.where(rgba[..., 3] > 10)
    if len(xs) == 0 or len(ys) == 0:
        return im.convert("RGBA")
    h, w = rgba.shape[:2]
    x0 = max(0, int(xs.min()) - pad_px)
    y0 = max(0, int(ys.min()) - pad_px)
    x1 = min(w, int(xs.max()) + 1 + pad_px)
    y1 = min(h, int(ys.max()) + 1 + pad_px)
    return Image.fromarray(rgba[y0:y1, x0:x1])


def _render_emblem_bytes_to_rgba(raw_bytes: bytes, mime: str = "", url: str = "", target_px: int = 640) -> Image.Image | None:
    is_svg = (
        "svg" in (mime or "").lower()
        or url.lower().split("?")[0].endswith(".svg")
        or b"<svg" in raw_bytes[:1024].lower()
    )
    if is_svg:
        try:
            doc = fitz.open(stream=raw_bytes, filetype="svg")
            if len(doc) > 0:
                pg = doc[0]
                rw, rh = max(1.0, float(pg.rect.width)), max(1.0, float(pg.rect.height))
                scale = float(target_px) / max(rw, rh)
                pix = pg.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=True)
                im = Image.frombytes("RGBA", (pix.width, pix.height), pix.samples)
                doc.close()
                return _trim_transparent_rgba(im, pad_px=12)
        except Exception:
            pass
    try:
        im = Image.open(io.BytesIO(raw_bytes))
        im.load()
        rgba = _knockout_exterior_white_to_rgba(im)
        rgba = _trim_transparent_rgba(rgba, pad_px=12)
        if max(rgba.size) > target_px * 2:
            ratio = float(target_px) / float(max(rgba.size))
            rgba = rgba.resize(
                (max(32, int(round(rgba.width * ratio))), max(32, int(round(rgba.height * ratio)))),
                Image.Resampling.LANCZOS,
            )
        return rgba
    except Exception:
        return None


def fetch_school_emblem(
    school_name: str,
    out_path: str | Path,
) -> dict[str, Any]:
    """Resolve and download a crisp transparent RGBA university/institute seal or emblem PNG."""
    dest = Path(out_path).resolve()
    if dest.is_dir() or not dest.suffix:
        dest = dest / "school_emblem.png"
    dest.parent.mkdir(parents=True, exist_ok=True)
    q_school = _clean_ws(school_name)
    if not q_school:
        raise ValueError("school_name must not be empty")

    candidate_file_titles: list[str] = []
    direct_image_urls: list[tuple[str, str, str]] = []  # (label, url, mime)
    en_title = ""

    _WIKI_SISTER_NOISE = (
        "wikisource", "wiktionary", "wikiquote", "wikinews", "wikibooks",
        "wikiversity", "wikivoyage", "wikimedia", "wikipedia", "mediawiki",
        "commons-logo", "wikidata", "disambig", "question_book", "ambox",
        "edit-clear", "padlock", "portal", "symbol", "stub", "nuvola",
        "crystal", "oojs", "red_pencil", "increase", "decrease", "steady",
        "campus", "building", "gate", "stadium", "map", "flag_of", "president",
    )

    def _matches_school_tokens(filename: str, zh_q: str, en_q: str) -> bool:
        low_f = filename.lower().replace("_", " ").replace("-", " ")
        if zh_q and any(seg in filename for seg in (zh_q, zh_q.replace("大学", ""), zh_q.replace("学院", "")) if len(seg) >= 2):
            return True
        en_tokens = [
            t for t in re.split(r"[^a-z0-9]+", (en_q or "").lower())
            if len(t) >= 3 and t not in ("the", "and", "for", "university", "institute", "college", "technology", "science", "national", "china", "chinese", "state", "city")
        ]
        if en_tokens and any(tok in low_f for tok in en_tokens):
            return True
        # Initials match, e.g. ZJU, SJTU, USTC, PKU, THU, MIT
        initials = "".join(
            t[0] for t in re.split(r"[^a-z0-9]+", (en_q or "").lower())
            if t and t not in ("of", "the", "and", "in", "at", "for")
        )
        if len(initials) >= 3 and re.search(rf"\b{re.escape(initials)}\b", low_f):
            return True
        return False

    with httpx.Client(headers=_HTTP_HEADERS, follow_redirects=True, timeout=22.0) as client:
        # Stage 1: Wikipedia infobox pageimages + Wikidata P158/P154/P94 + school-matched page SVG/PNGs
        has_cjk = any("\u4e00" <= ch <= "\u9fff" for ch in q_school)
        wiki_hosts = ["https://zh.wikipedia.org/w/api.php", "https://en.wikipedia.org/w/api.php"] if has_cjk else ["https://en.wikipedia.org/w/api.php", "https://zh.wikipedia.org/w/api.php"]
        qids: list[str] = []
        page_images_raw: list[str] = []
        for whost in wiki_hosts:
            try:
                sr = client.get(
                    whost,
                    params={
                        "action": "query",
                        "format": "json",
                        "list": "search",
                        "srsearch": q_school,
                        "srlimit": "2",
                    },
                )
                hits = ((sr.json().get("query") or {}).get("search") or [])
                if not hits:
                    continue
                top_title = str(hits[0].get("title") or "").strip()
                if not top_title:
                    continue
                if "en.wikipedia.org" in whost and not en_title:
                    en_title = top_title
                pr = client.get(
                    whost,
                    params={
                        "action": "query",
                        "format": "json",
                        "titles": top_title,
                        "redirects": "1",
                        "prop": "pageprops|pageimages|images|langlinks",
                        "piprop": "original|name",
                        "imlimit": "40",
                        "lllang": "en",
                    },
                )
                pages = ((pr.json().get("query") or {}).get("pages") or {}).values()
                for pg in pages:
                    pprops = pg.get("pageprops") or {}
                    qid = str(pprops.get("wikibase_item") or "").strip()
                    if qid and qid not in qids:
                        qids.append(qid)
                    for ll in pg.get("langlinks") or []:
                        if ll.get("lang") == "en" and ll.get("*"):
                            en_title = str(ll["*"]).strip()
                    # Check infobox primary pageimage if it looks like a seal/logo/SVG
                    orig_pi = pg.get("original") or {}
                    pi_name = str(pg.get("pageimage") or pprops.get("page_image_free") or pprops.get("page_image") or "").strip()
                    if orig_pi.get("source") and pi_name:
                        low_pi = pi_name.lower()
                        if not any(b in low_pi for b in _WIKI_SISTER_NOISE) and (
                            low_pi.endswith(".svg") or any(k in low_pi for k in ("seal", "emblem", "logo", "crest", "badge", "coat", "校徽", "院徽", "标志"))
                        ):
                            direct_image_urls.append((pi_name, str(orig_pi["source"]), "image/svg+xml" if low_pi.endswith(".svg") else ""))
                    for im_ent in pg.get("images") or []:
                        im_t = str(im_ent.get("title") or "").replace("File:", "").replace("图像:", "").replace("文件:", "").strip()
                        page_images_raw.append(im_t)
            except Exception:
                continue

        # Also query en.wikipedia directly by resolved en_title if we started from zh.wikipedia
        if has_cjk and en_title:
            try:
                pr_en = client.get(
                    "https://en.wikipedia.org/w/api.php",
                    params={
                        "action": "query",
                        "format": "json",
                        "titles": en_title,
                        "redirects": "1",
                        "prop": "pageimages|images",
                        "piprop": "original|name",
                        "imlimit": "40",
                    },
                )
                for pg_e in ((pr_en.json().get("query") or {}).get("pages") or {}).values():
                    orig_pi_e = pg_e.get("original") or {}
                    pi_name_e = str(pg_e.get("pageimage") or "").strip()
                    if orig_pi_e.get("source") and pi_name_e:
                        low_pe = pi_name_e.lower()
                        if not any(b in low_pe for b in _WIKI_SISTER_NOISE) and (
                            low_pe.endswith(".svg") or any(k in low_pe for k in ("seal", "emblem", "logo", "crest", "badge", "coat"))
                        ):
                            direct_image_urls.append((pi_name_e, str(orig_pi_e["source"]), "image/svg+xml" if low_pe.endswith(".svg") else ""))
                    for im_ent in pg_e.get("images") or []:
                        im_t = str(im_ent.get("title") or "").replace("File:", "").strip()
                        page_images_raw.append(im_t)
            except Exception:
                pass

        for im_t in page_images_raw:
            low_im = im_t.lower()
            if any(bad in low_im for bad in _WIKI_SISTER_NOISE):
                continue
            if any(k in low_im for k in ("seal", "emblem", "logo", "crest", "badge", "coat", "校徽", "院徽", "标志")) and _matches_school_tokens(im_t, q_school, en_title):
                if im_t not in candidate_file_titles:
                    candidate_file_titles.append(im_t)

        # Try direct infobox pageimage URLs first if any matched!
        for d_title, d_url, d_mime in direct_image_urls:
            try:
                br = client.get(d_url, timeout=18.0)
                if br.status_code == 200:
                    rgba = _render_emblem_bytes_to_rgba(br.content, mime=d_mime, url=d_url, target_px=640)
                    if rgba is not None and min(rgba.size) >= 96:
                        rgba.save(dest, format="PNG", optimize=True)
                        alpha_arr = np.asarray(rgba)[..., 3]
                        return {
                            "school": q_school,
                            "resolved_en": en_title,
                            "file_title": d_title,
                            "path": str(dest),
                            "size_px": [rgba.width, rgba.height],
                            "has_transparency": bool((alpha_arr < 240).any()),
                            "source": "wikipedia_infobox",
                        }
            except Exception:
                continue

        # Check Wikidata official claims P158 (seal), P154 (logo image), P94 (coat of arms)
        wikidata_first: list[str] = []
        for qid in qids[:2]:
            try:
                wd = client.get(
                    "https://www.wikidata.org/w/api.php",
                    params={
                        "action": "wbgetclaims",
                        "format": "json",
                        "entity": qid,
                    },
                )
                claims = (wd.json().get("claims") or {})
                for prop_id in ("P158", "P154", "P94"):
                    for cl in claims.get(prop_id) or []:
                        val = (((cl.get("mainsnak") or {}).get("datavalue") or {}).get("value"))
                        if isinstance(val, str) and val.strip() and not any(b in val.lower() for b in _WIKI_SISTER_NOISE):
                            if val.strip() not in wikidata_first:
                                wikidata_first.append(val.strip())
            except Exception:
                continue

        ordered_titles = [t for t in candidate_file_titles if t not in wikidata_first] + wikidata_first
        # Prefer circular SVG seals/emblems over horizontal wordmarks when circular seal exists
        ordered_titles.sort(
            key=lambda fn: (
                0 if any(k in fn.lower() for k in ("seal", "emblem", "crest", "校徽", "院徽")) else 1,
                0 if fn.lower().endswith(".svg") else 1,
            )
        )

        # Try resolving ordered Commons/Wikipedia file titles first
        for ftitle in ordered_titles[:8]:
            for api_base in ("https://commons.wikimedia.org/w/api.php", "https://zh.wikipedia.org/w/api.php", "https://en.wikipedia.org/w/api.php"):
                try:
                    ir = client.get(
                        api_base,
                        params={
                            "action": "query",
                            "format": "json",
                            "titles": f"File:{ftitle}",
                            "prop": "imageinfo",
                            "iiprop": "url|mime|size",
                            "iiurlwidth": "800",
                        },
                    )
                    pages_i = ((ir.json().get("query") or {}).get("pages") or {}).values()
                    for pg_i in pages_i:
                        iinfo = (pg_i.get("imageinfo") or [{}])[0]
                        raw_url = str(iinfo.get("url") or "")
                        thumb_url = str(iinfo.get("thumburl") or "")
                        mime = str(iinfo.get("mime") or "")
                        dl_u = raw_url if ("svg" in mime.lower() or raw_url.lower().endswith(".svg")) else (thumb_url or raw_url)
                        if not dl_u:
                            continue
                        blob_r = client.get(dl_u, timeout=18.0)
                        if blob_r.status_code != 200:
                            continue
                        rgba = _render_emblem_bytes_to_rgba(blob_r.content, mime=mime, url=dl_u, target_px=640)
                        if rgba is None or min(rgba.size) < 96:
                            continue
                        rgba.save(dest, format="PNG", optimize=True)
                        alpha_arr = np.asarray(rgba)[..., 3]
                        return {
                            "school": q_school,
                            "resolved_en": en_title,
                            "file_title": ftitle,
                            "path": str(dest),
                            "size_px": [rgba.width, rgba.height],
                            "has_transparency": bool((alpha_arr < 240).any()),
                            "source": api_base.split("/w/")[0],
                        }
                except Exception:
                    continue

        # Stage 2: Direct Wikimedia Commons search fallback (SVG first, then PNG)
        search_terms = [q_school] + ([en_title] if en_title and en_title.lower() != q_school.lower() else [])
        commons_queries: list[str] = []
        for st in search_terms:
            commons_queries.append(f"{st} (seal OR emblem OR logo OR 校徽) filetype:drawing")
            commons_queries.append(f"{st} (seal OR emblem OR logo OR 校徽) filetype:bitmap")

        for gsr_q in commons_queries:
            try:
                cr = client.get(
                    "https://commons.wikimedia.org/w/api.php",
                    params={
                        "action": "query",
                        "format": "json",
                        "generator": "search",
                        "gsrnamespace": "6",
                        "gsrsearch": gsr_q,
                        "gsrlimit": "10",
                        "prop": "imageinfo",
                        "iiprop": "url|mime|size",
                        "iiurlwidth": "800",
                    },
                )
                pages_c = list(((cr.json().get("query") or {}).get("pages") or {}).values())
                pages_c.sort(
                    key=lambda p: (
                        0 if any(k in str(p.get("title", "")).lower() for k in ("seal", "emblem", "校徽", "logo")) else 1,
                        0 if str(p.get("title", "")).lower().endswith(".svg") else 1,
                    )
                )
                for pg_c in pages_c:
                    ftitle = str(pg_c.get("title") or "").replace("File:", "").strip()
                    if any(bad in ftitle.lower() for bad in ("campus", "building", "map", "flag_of", "stadium", "library_photo")):
                        continue
                    iinfo = (pg_c.get("imageinfo") or [{}])[0]
                    raw_url = str(iinfo.get("url") or "")
                    thumb_url = str(iinfo.get("thumburl") or "")
                    mime = str(iinfo.get("mime") or "")
                    if not any(m in mime.lower() for m in ("svg", "png", "webp", "jpeg")):
                        continue
                    dl_u = raw_url if ("svg" in mime.lower() or raw_url.lower().endswith(".svg")) else (thumb_url or raw_url)
                    if not dl_u:
                        continue
                    blob_r = client.get(dl_u, timeout=18.0)
                    if blob_r.status_code != 200:
                        continue
                    rgba = _render_emblem_bytes_to_rgba(blob_r.content, mime=mime, url=dl_u, target_px=640)
                    if rgba is None or min(rgba.size) < 96:
                        continue
                    rgba.save(dest, format="PNG", optimize=True)
                    alpha_arr = np.asarray(rgba)[..., 3]
                    return {
                        "school": q_school,
                        "resolved_en": en_title,
                        "file_title": ftitle,
                        "path": str(dest),
                        "size_px": [rgba.width, rgba.height],
                        "has_transparency": bool((alpha_arr < 240).any()),
                        "source": "commons_search",
                    }
            except Exception:
                continue

    raise RuntimeError(f"Could not find an open-access emblem for {q_school!r}; please provide a local PNG/SVG path to --emblem.")
