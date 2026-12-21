"""Rebuild ``src/openppt/data/anchor_pool_v1.json`` from an anchor-pool sweep (``pool.json``).

The sweep assembles every template once as the only anchor of a 12-page outline (cover, TOC, 4 chapter dividers,
content, closing) and grades it: A = native TOC, closing and all 4 dividers, no dropped page; B = native TOC and
closing, dividers omitted / borrowed (or one content page dropped); C = not an anchor. Only A and B are shipped.

    PYTHONPATH=src python scripts/build_anchor_pool.py <pool.json> [--tree previews_tree.json] [-o <out.json>]

``--augment`` (the v0.6.2 re-sweep) instead reads the shipped pool and merges a structure re-sweep of the flagship
decks (``--sweep <dir>`` with one ``<code>.json`` per deck from ``assemble --max-donors 1`` on the current engine,
``--review scripts/anchor_pool_review.json`` with the visual verdicts):

    PYTHONPATH=src python scripts/build_anchor_pool.py --augment --sweep <res dir> --review scripts/anchor_pool_review.json
        [--tree previews_tree.json] [--sci-previews <dir of Sxxx_sheet.jpg>] [--deck-previews <dir of Dxxx_sheet.jpg>]

* class A / B / "S" per deck: A / B as above (a deck whose TOC / closing are now native after the catalog fix moves
  up from C); S = a TOC and / or closing the engine supplied (borrowed from a same-colour, same-stage, photo-free
  donor per ``donor_style``, or the anchor's own page restyled = ``母版页合成``) that the review marked
  ``structure: "ok"`` (readable, no leftover text); what was supplied goes to ``supplied``. An S deck is re-judged by
  every re-sweep (it stands on the engine's current borrowing); A / B decks keep their class;
* ``imagery`` / ``fx`` per flagship deck (``anchor_pool.classify_imagery``, overridden by the review);
* ``imagery_slots`` (review): the deck's domain imagery sits only in replaceable picture slots (none in masters /
  layouts), so it is offered as neutral for off-topic generic topics and the engine hides those pictures;
* ``tone`` (review, main tone first: formal / warm / tech / academic / business) and ``subject_pics`` (review:
  ``{tag: [[w, h], ...]}`` pixel sizes of subject / brand pictures the engine hides when the topic does not name the tag);
* ``heading``: content pages of the sweep whose title slot holds fewer than 13 characters (``title_over_cap``).

Flagship preview sheets get the vault's LFS sha256 and size, read from the Hugging Face tree listing of
``previews/decks`` (``--tree`` reuses a saved listing). Scientific preview sheets (``--sci-previews``, the first 6
pages rendered 3 x 2 by the Colab job) get ``previews/sci/Sxxx_sheet.jpg`` with their own sha256 and size; the files
are uploaded to that path of the scientific dataset. A flagship deck the vault has no sheet for takes one from
``--deck-previews`` (full deck, 4 columns, rendered from the cleaned file) at ``previews/decks/Dxxx_sheet.jpg``. Chart / comparison-table page counts come from the cached
slide banks; scientific topics are the deck kinds of ``anchor_pool.sci_kinds``. ``photo_pages`` is how many placed sweep pages carried photo frames although the sweep outline had no
images (a photo-heaviness index).
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import urllib.request
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "src"))

import openppt.cli  # noqa: E402,F401  (import order: breaks the scene_bank <-> rewriter cycle)
from openppt.scene_bank.anchor_pool import sci_kinds  # noqa: E402
from openppt.scene_bank.cool_bank import _resolve_ms_root, load_cool_bank  # noqa: E402
from openppt.scene_bank.scene_validator import chart_count, comparison_table_count  # noqa: E402
from openppt.scene_bank.scientific_bank import _resolve_hf_root  # noqa: E402

SCI_PREVIEW_DIR = "previews/sci"  # pool-relative path of the scientific preview sheets in the scientific dataset
_TREE_URLS = (
    "https://huggingface.co/api/datasets/Luohui1/pptx-cool-vault-v13/tree/main/previews/decks",
    "https://hf-mirror.com/api/datasets/Luohui1/pptx-cool-vault-v13/tree/main/previews/decks",
)
# Scientific colour families of the slide bank -> catalog hue words.
_SCI_FAMILY_HUE = {
    "nsfc_navy": "蓝", "crimson_award": "红", "academic_purple": "紫", "warm_academic": "棕橙",
    "teal_lab": "青", "slate_minimal": "灰",
}
_NAME_HUES = (
    ("黑金", "黑金"), ("海岸线蓝", "蓝"), ("海军蓝", "蓝"), ("浙大蓝", "蓝"), ("深蓝", "蓝"), ("蓝", "蓝"),
    ("北大红", "红"), ("中国红", "红"), ("红", "红"), ("清华紫", "紫"), ("紫", "紫"), ("中山绿", "绿"),
    ("墨绿", "绿"), ("绿", "绿"), ("青", "青"), ("高级灰", "灰"), ("灰", "灰"), ("橙", "棕橙"), ("棕", "棕橙"),
)


def _tree(path: str | None) -> dict[str, dict]:
    if path:
        items = json.loads(Path(path).read_text(encoding="utf-8"))
    else:
        items = None
        for url in _TREE_URLS:
            try:
                req = urllib.request.Request(url, headers={"User-Agent": "openppt/0.3"})
                with urllib.request.urlopen(req, timeout=60) as resp:
                    items = json.loads(resp.read().decode("utf-8"))
                break
            except Exception as exc:  # noqa: BLE001 - try the mirror
                print(f"tree listing failed at {url}: {exc}", file=sys.stderr)
        if items is None:
            raise SystemExit("could not list previews/decks on the vault")
    out = {}
    for e in items:
        oid = (e.get("lfs") or {}).get("oid")
        if e.get("type") == "file" and oid:
            out[str(e["path"])] = {"sha256": oid, "size": int(e.get("size") or (e.get("lfs") or {}).get("size") or 0)}
    return out


def _name_hue(name: str) -> str | None:
    for word, hue in _NAME_HUES:
        if word in name:
            return hue
    return None


def _fit_from_bank(deck: dict | None) -> tuple[int | None, int | None]:
    if not deck:
        return None, None
    pages = [s for s in deck.get("slides") or [] if isinstance(s, dict) and int(s.get("p") or 0) > 1]
    pages = [s for s in pages if s.get("scene") not in ("closing", "instruction_help", "template_promo")]
    return (
        sum(1 for s in pages if chart_count(s) >= 1),
        sum(1 for s in pages if comparison_table_count(s) >= 1),
    )


_STRUCT = ("toc", "closing")
_CAP_RE = re.compile(r"标题位最多\s*(\d+)\s*字")


_OWN_PAGE_ROLES = ("anchor_synth", "anchor_adapt")  # the anchor's own page restyled for the scene


def _state(roles: list[str]) -> str:
    if not roles:
        return "omitted"
    if all(x == "anchor" for x in roles):
        return "native"
    if all(x == "donor" for x in roles):
        return "borrowed"
    if all(x in _OWN_PAGE_ROLES for x in roles):
        return "synth"
    return "mixed"


def _heading_from_sweep(asm: dict) -> dict | None:
    per = asm.get("per_slide") or []
    content = [i for i, sc, _ in per if sc not in ("cover", "toc", "section_divider", "closing")]
    if not content:
        return None
    caps: dict[int, int] = {}
    for code, _lvl, page, msg in asm.get("issues") or []:
        m = _CAP_RE.search(str(msg))
        if code == "title_over_cap" and m:
            caps[page] = int(m.group(1))
    return {"pages": len(content), "short": min(len(caps), len(content)), "min_cap": min(caps.values()) if caps else None}


def classify_sweep(rec: dict) -> dict:
    """Class (A / B / S / C), reasons, supplied pages and fit numbers of one structure-sweep record."""
    a = rec.get("asm")
    if not a:
        return {"cls": "C", "reasons": ["错误:" + str(rec.get("error") or "no_output")[:120]]}
    per = a.get("per_slide") or []
    # The assembler's per-slide summary reports a restyled own page (anchor_synth / anchor_adapt) as "anchor"; the
    # saved plan keeps that role but predates the late donor swap of a TOC / closing, so a "donor" there wins.
    own = {int(x[0]): str(x[2]) for x in rec.get("plan") or [] if x and x[0] is not None and x[2] in _OWN_PAGE_ROLES}
    per = [(i, sc, ro if ro == "donor" else own.get(int(i), ro)) for i, sc, ro in per]
    roles: dict[str, list[str]] = {}
    for _i, sc, ro in per:
        roles.setdefault(sc, []).append(ro)
    toc, clo = _state(roles.get("toc", [])), _state(roles.get("closing", []))
    if toc == "omitted" and any(isinstance(g, dict) and g.get("reason") == "navbar_deck_has_no_toc" for g in a.get("scene_gaps") or []):
        toc = "navbar"  # the deck's own top navigation bar stands in for a TOC page
    cp = a.get("chapter_pages") or {}
    req_div = (cp.get("requested") or {}).get("section_divider", 4)
    dv = roles.get("section_divider", [])
    n_nat, n_bor = sum(1 for x in dv if x == "anchor"), sum(1 for x in dv if x == "donor")
    dstate = "native" if n_nat == req_div else ("omitted" if not dv else ("borrowed" if n_bor and not n_nat else "partial"))
    dropped = [i for i in a.get("issues") or [] if i[0] == "page_dropped"]
    nd_drop = [i for i in dropped if "section_divider" not in str(i[3])]
    health = (a.get("health") or {}).get("score")
    out: dict = {"toc": toc, "closing": clo, "dividers": dstate, "heading": _heading_from_sweep(a),
                 "photo_pages": sum(1 for i in a.get("issues") or [] if i[0] == "photo_slots_extra"), "health": health}
    bad = []
    if toc in ("omitted", "mixed"):
        bad.append(f"目录页{ {'omitted': '缺失', 'mixed': '部分借用'}[toc] }")
    if clo in ("omitted", "mixed"):
        bad.append(f"封底{ {'omitted': '缺失', 'mixed': '部分借用'}[clo] }")
    if len(nd_drop) > 1:
        bad.append(f"非过渡页被丢{len(nd_drop)}页")
    if rec.get("rc"):
        bad.append(f"assemble rc={rec['rc']}")
    if health is not None and health < 50:
        bad.append(f"健康分{health}<50")
    if bad:
        return {**out, "cls": "C", "reasons": bad}
    if toc in ("native", "navbar") and clo == "native":
        if dstate == "native" and not dropped:
            return {**out, "cls": "A", "reasons": []}
        reasons = []
        if dstate != "native":
            reasons.append({"omitted": "过渡页省略", "borrowed": "过渡页借用", "partial": "过渡页部分借用/省略"}[dstate])
        if nd_drop:
            reasons.append("丢1页内容页")
        return {**out, "cls": "B", "reasons": reasons}
    donors = {int(d["slide"]): str(d.get("deck_name") or "") for d in a.get("donor_slides") or [] if isinstance(d, dict)}
    supplied = {}
    for key, st in (("toc", toc), ("closing", clo)):
        if st in ("native", "navbar"):
            supplied[key] = ""
        elif st == "synth":
            supplied[key] = "母版页合成"
        else:
            names = sorted({donors.get(i, "") for i, sc, ro in per if sc == key and ro == "donor"} - {""})
            supplied[key] = "借同色系 " + "、".join(names) if names else "借页"
    return {**out, "cls": "S?", "reasons": [], "supplied": supplied}


def augment(args: argparse.Namespace) -> int:
    from openppt.scene_bank.anchor_pool import classify_imagery  # noqa: PLC0415
    from openppt.scene_bank.flagship_catalog import load_flagship_catalog  # noqa: PLC0415

    base_path = Path(args.base)
    base = json.loads(base_path.read_text(encoding="utf-8"))
    rows = {r["code"]: r for r in base["anchors"]}
    review = json.loads(Path(args.review).read_text(encoding="utf-8")) if args.review else {}
    catalog = {d["code"]: d for d in load_flagship_catalog()}
    tree = _tree(args.tree) if args.tree else {}
    manifest = json.loads((_resolve_ms_root(None) / "manifest_v12.json").read_text(encoding="utf-8"))
    rel_by_code = {d["deck_code"]: d["orig_rel"] for d in manifest.get("decks") or [] if d.get("deck_code")}
    flag_bank = {d.get("rel"): d for d in load_cool_bank(None).get("decks") or []}
    swept: dict[str, dict] = {}
    for f in sorted(Path(args.sweep).glob("D*.json")) if args.sweep else []:
        rec = json.loads(f.read_text(encoding="utf-8"))
        swept[rec["id"]] = classify_sweep(rec)
    summary: dict[str, list] = {"new_A": [], "new_B": [], "new_S": [], "dropped": [], "kept": []}
    for code, res in swept.items():
        cat = catalog.get(code)
        if not cat or cat.get("verdict") == "淘汰":
            continue
        rv = review.get(code) or {}
        cls = res["cls"]
        if cls == "S?":
            cls = "S" if rv.get("structure") == "ok" else "C"
        old = rows.get(code)
        if cls == "C":
            if old and old["cls"] in ("A", "B"):
                summary["kept"].append(code)  # shipped before: a failed re-sweep does not remove it
            else:
                if old:  # an S deck stands on the engine's current borrowing, so the re-sweep decides it
                    del rows[code]
                summary["dropped"].append(code)
            continue
        rel = rel_by_code.get(code)
        charts, tables = _fit_from_bank(flag_bank.get(rel))
        rec = old or {
            "code": code, "mode": "flagship_3d", "name": cat["name"], "rel": rel, "hue": cat.get("hue"),
            "polarity": cat.get("polarity"), "style": list(cat.get("style") or []), "topics": list(cat.get("topics") or []),
            "one_line": cat.get("one_line") or "", "preview": None, "health": res.get("health"),
            "fit": {"charts": charts, "tables": tables, "photo_pages": res["photo_pages"]},
        }
        pv = f"previews/decks/{code}_sheet.jpg"
        if not rec.get("preview") and pv in tree:
            rec["preview"] = {"path": pv, **tree[pv]}
        own = Path(args.deck_previews) / f"{code}_sheet.jpg" if args.deck_previews else None
        if not rec.get("preview") and own is not None and own.is_file():  # vault has no sheet: one rendered for upload
            data = own.read_bytes()
            rec["preview"] = {"path": pv, "sha256": hashlib.sha256(data).hexdigest(), "size": len(data)}
        if old is None or old["cls"] == "S":
            rec["cls"] = cls
            rec["reasons"] = res["reasons"]
            rec.pop("supplied", None)
            if cls == "S":
                how = {"native": "原生", "navbar": "导航栏代替", "synth": "母版页合成", "borrowed": "借用"}
                rec["reasons"] = [f"目录{how.get(res['toc'], '借用')}", f"封底{how.get(res['closing'], '借用')}"]
                rec["supplied"] = {k: v for k, v in (res.get("supplied") or {}).items() if v}
            rows[code] = rec
            summary[f"new_{cls}" if old is None else "kept"].append(code)
        if res.get("heading"):
            rec["heading"] = res["heading"]
    for code, rec in rows.items():
        sheet = Path(args.sci_previews) / f"{code}_sheet.jpg" if args.sci_previews else None
        if rec.get("mode") == "scientific" and sheet is not None and sheet.is_file():
            data = sheet.read_bytes()
            rec["preview"] = {"path": f"{SCI_PREVIEW_DIR}/{code}_sheet.jpg",
                              "sha256": hashlib.sha256(data).hexdigest(), "size": len(data)}
        if rec.get("mode") != "flagship_3d":
            continue
        tags, fx = classify_imagery(rec)
        ov = review.get(code) or {}
        rec["imagery"] = list(ov["imagery"]) if "imagery" in ov else tags
        rec["fx"] = bool(ov["fx"]) if "fx" in ov else fx
        if ov.get("imagery_slots"):  # domain imagery only in replaceable picture slots: offered as neutral, pictures hidden
            rec["imagery_slots"] = True
        else:
            rec.pop("imagery_slots", None)
        # Reviewed tone (main first; else anchor_pool.classify_tone at ranking) and subject / brand pictures by pixel
        # size (hidden at rewrite when the topic does not name their tag; ``brand`` always).
        for key in ("tone", "subject_pics"):
            if ov.get(key):
                rec[key] = ov[key]
            else:
                rec.pop(key, None)
    out = sorted(rows.values(), key=lambda x: (x["mode"] != "flagship_3d", {"A": 0, "S": 1, "B": 2}[x["cls"]], x["code"]))
    head = {k: v for k, v in base.items() if k != "anchors"}
    head["version"] = 2
    head["source"] = (
        "锚点池扫描（每套模板单独当母版组装 12 页大纲：封面、目录、4 章过渡页、内容页、封底）；"
        "A = 目录/封底/4 张过渡页都是母版原生且没丢页，B = 目录和封底原生、过渡页省略或借用，"
        "S = 目录/封底由引擎同色系补齐且渲染复核过（supplied 记录补了什么）；"
        "imagery / fx = 模板意象与霓虹光效标签，heading = 标题位容量（short = 放不下 13 字句子的页数）"
    )
    head["counts"] = {
        m: {c: sum(1 for x in out if x["mode"] == m and x["cls"] == c) for c in ("A", "S", "B")}
        for m in ("flagship_3d", "scientific")
    }
    body = ",\n".join(json.dumps(x, ensure_ascii=False, separators=(",", ":")) for x in out)
    text = json.dumps(head, ensure_ascii=False)[:-1] + ',"anchors":[\n' + body + "\n]}\n"
    json.loads(text)
    Path(args.output or base_path).write_text(text, encoding="utf-8")
    print(json.dumps({"written": str(args.output or base_path), **head["counts"], **{k: v for k, v in summary.items()}}, ensure_ascii=False))
    return 0


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("pool", nargs="?")
    ap.add_argument("--augment", action="store_true", help="merge a structure re-sweep + imagery into the shipped pool")
    ap.add_argument("--base", default=str(REPO / "src" / "openppt" / "data" / "anchor_pool_v1.json"))
    ap.add_argument("--sweep", default=None, help="dir of <code>.json from the flagship structure re-sweep")
    ap.add_argument("--review", default=None, help="visual verdicts (anchor_pool_review.json)")
    ap.add_argument("--tree", default=None, help="saved HF tree listing of previews/decks (JSON list)")
    ap.add_argument("--sci-previews", default=None,
                    help="dir of Sxxx_sheet.jpg (scientific preview sheets, uploaded to previews/sci/ of the dataset)")
    ap.add_argument("--deck-previews", default=None,
                    help="dir of Dxxx_sheet.jpg for flagship decks the vault has no sheet for (uploaded to previews/decks/)")
    ap.add_argument("-o", "--output", default=str(REPO / "src" / "openppt" / "data" / "anchor_pool_v1.json"))
    args = ap.parse_args()
    if args.augment:
        return augment(args)
    if not args.pool:
        ap.error("pool.json is required without --augment")

    pool = json.loads(Path(args.pool).read_text(encoding="utf-8"))
    tree = _tree(args.tree)
    manifest = json.loads((_resolve_ms_root(None) / "manifest_v12.json").read_text(encoding="utf-8"))
    rel_by_code = {d["deck_code"]: d["orig_rel"] for d in manifest.get("decks") or [] if d.get("deck_code")}
    flag_bank = {d.get("rel"): d for d in load_cool_bank(None).get("decks") or []}
    sci_bank_p = _resolve_hf_root(None) / "scientific_slide_bank.json"
    sci_bank = (
        {d.get("rel"): d for d in json.loads(sci_bank_p.read_text(encoding="utf-8")).get("decks") or []}
        if sci_bank_p.is_file() else {}
    )

    rows = []
    for r in pool:
        if r.get("cls") not in ("A", "B"):
            continue
        flagship = r.get("kind") == "flagship"
        rel = rel_by_code.get(r["code"]) if flagship else r.get("rel")
        bank_deck = (flag_bank if flagship else sci_bank).get(rel)
        charts, tables = _fit_from_bank(bank_deck)
        hue = r.get("hue") or _name_hue(str(r.get("name") or ""))
        if not hue and bank_deck:
            hue = _SCI_FAMILY_HUE.get(str(bank_deck.get("color_family") or ""))
        prev = None
        if r.get("preview") and r["preview"] in tree:
            prev = {"path": r["preview"], **tree[r["preview"]]}
        rows.append({
            "code": r["code"],
            "mode": "flagship_3d" if flagship else "scientific",
            "cls": r["cls"],
            "name": r.get("name"),
            "rel": rel,
            "hue": hue,
            "polarity": r.get("polarity"),
            "style": list(r.get("style") or []) if flagship else (["导航栏"] if "导航栏" in str(r.get("name")) else []),
            # Scientific decks carry no screened labels: their kinds (基金申报 / 开题 / 组会/文献 ...) from the name.
            "topics": list(r.get("topics") or []) if flagship else sci_kinds(str(r.get("name") or "")),
            "one_line": r.get("one_line") or "",
            "preview": prev,
            "reasons": list(r.get("reasons") or []),
            "fit": {
                "charts": charts,
                "tables": tables,
                "photo_pages": int((r.get("issue_codes") or {}).get("photo_slots_extra") or 0),
            },
            "health": r.get("health"),
        })
    rows.sort(key=lambda x: (x["mode"] != "flagship_3d", x["cls"], x["code"]))
    head = {
        "version": 1,
        "source": "锚点池扫描（每套模板单独当母版组装 12 页大纲：封面、目录、4 章过渡页、内容页、封底）；"
                  "A = 目录/封底/4 张过渡页都是母版原生且没丢页，B = 目录和封底原生、过渡页省略或借用",
        "counts": {
            m: {c: sum(1 for x in rows if x["mode"] == m and x["cls"] == c) for c in ("A", "B")}
            for m in ("flagship_3d", "scientific")
        },
    }
    body = ",\n".join(json.dumps(x, ensure_ascii=False, separators=(",", ":")) for x in rows)
    text = json.dumps(head, ensure_ascii=False)[:-1] + ',"anchors":[\n' + body + "\n]}\n"
    json.loads(text)  # well-formed
    Path(args.output).write_text(text, encoding="utf-8")
    print(json.dumps({"written": args.output, **head["counts"],
                      "no_preview": [x["code"] for x in rows if x["mode"] == "flagship_3d" and not x["preview"]],
                      "no_hue": sum(1 for x in rows if not x["hue"])}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
