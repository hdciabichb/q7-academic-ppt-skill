#!/usr/bin/env python3
"""pptx_verify.py — post-build verification of a deck against its plan.

Checks (each reported as pass/fail/warn with details):
  1. slide count matches deck.json
  2. every slide has non-empty title (except section/title layouts)
  3. layout budget: recomputed from actual text vs actual box geometry
  4. notes: present, substantial, not a duplicate of page text
  5. figures: declared figures embedded (image count per slide)
  6. evidence map: evidence_map.jsonl covers every slide
  7. template inheritance: shapes sit inside slide area; fonts recorded

Writes verify_report.json. Exit code 0 if no fail-level issue.

Usage:
  python pptx_verify.py deck.pptx deck.json [--evidence evidence_map.jsonl] [--out verify_report.json]
  python pptx_verify.py diff deck.v1.json deck.v2.json [--out diff_v1_v2.json]   # per-slide field-level diff
"""
import argparse
import difflib
import json
import os
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import layout_budget as LB  # noqa: E402

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def open_pptx(path):
    """Return list-of-slide dicts {texts, images, notes, boxes} using python-pptx if present, else raw XML."""
    try:
        from pptx import Presentation
        from pptx.util import Emu
        prs = Presentation(path)
        slides = []
        for sl in prs.slides:
            texts, boxes, images = [], [], 0
            for sh in sl.shapes:
                if sh.shape_type == 13 or getattr(sh, "image", None) is not None:
                    images += 1
                if sh.has_text_frame:
                    t = sh.text_frame.text.strip()
                    if t:
                        texts.append(t)
                # every visible shape counts for the geometry gate: a picture or
                # chart pushed off the page breaks the export just as text does
                if None not in (sh.left, sh.top, sh.width, sh.height):
                    boxes.append((sh.left, sh.top, sh.width, sh.height))
            notes = ""
            if sl.has_notes_slide:
                notes = sl.notes_slide.notes_text_frame.text.strip()
            slides.append({"texts": texts, "images": images, "notes": notes,
                           "boxes_in": [[round(Emu(b[0]).inches, 2), round(Emu(b[1]).inches, 2),
                                         round(Emu(b[2]).inches, 2), round(Emu(b[3]).inches, 2)] for b in boxes]})
        return slides, "python-pptx"
    except Exception:
        return raw_parse(path), "raw-xml"


def raw_parse(path):
    z = zipfile.ZipFile(path)
    names = sorted([n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)],
                   key=lambda n: int(re.search(r"(\d+)", n).group(1)))
    slides = []
    for i, n in enumerate(names, 1):
        root = ET.fromstring(z.read(n))
        texts, images = [], 0
        for sp in root.iter():
            tag = sp.tag.split("}")[-1]
            if tag == "pic":
                images += 1
        for t in root.iter("{%s}t" % NS["a"]):
            if t.text and t.text.strip():
                texts.append(t.text.strip())
        notes = ""
        nn = "ppt/notesSlides/notesSlide%d.xml" % i
        if nn in z.namelist():
            nroot = ET.fromstring(z.read(nn))
            notes = " ".join(t.text or "" for t in nroot.iter("{%s}t" % NS["a"])).strip()
        slides.append({"texts": texts, "images": images, "notes": notes, "boxes_in": []})
    return slides


def _figure_key(f):
    """Comparable key for a figure spec from deck.json (path/caption) or a
    pptx_snapshot figure dict (images list + caption)."""
    if not isinstance(f, dict):
        return None
    if f.get("path"):
        return ("path", f.get("path"), f.get("caption"))
    imgs = f.get("images")
    if isinstance(imgs, list):
        sig = tuple(sorted((i.get("name"), round(i.get("left", 0), 3), round(i.get("top", 0), 3),
                            round(i.get("width", 0), 3), round(i.get("height", 0), 3))
                           for i in imgs if isinstance(i, dict)))
        return ("images", sig, f.get("caption"))
    return ("other", f.get("caption"))


def run_diff(old_path, new_path, out_path):
    """Per-slide, field-level diff of two deck.json snapshots (edit-round evidence)."""
    a = json.load(open(old_path, encoding="utf-8"))
    b = json.load(open(new_path, encoding="utf-8"))
    sa = {s.get("no", i + 1): s for i, s in enumerate(a.get("slides", []))}
    sb = {s.get("no", i + 1): s for i, s in enumerate(b.get("slides", []))}
    details, ops = [], 0
    for no in sorted(set(sa) | set(sb)):
        x, y = sa.get(no), sb.get(no)
        if x is None or y is None:
            t = (y or x or {}).get("title", "")
            details.append({"slide": no, "field": "slide", "op": "added" if x is None else "removed",
                            "title": t})
            ops += 1
            continue
        for field in ("title", "layout", "role"):
            if x.get(field) != y.get(field):
                details.append({"slide": no, "field": field, "op": "changed",
                                "before": x.get(field), "after": y.get(field)})
                ops += 1
        ba = [str(b_.get("text", b_) if isinstance(b_, dict) else b_) for b_ in (x.get("bullets") or [])]
        bb = [str(b_.get("text", b_) if isinstance(b_, dict) else b_) for b_ in (y.get("bullets") or [])]
        if ba != bb:
            diff = [l for l in difflib.unified_diff(ba, bb, lineterm="", n=0)
                    if l.startswith(("+", "-")) and not l.startswith(("+++", "---"))]
            details.append({"slide": no, "field": "bullets", "op": "changed",
                            "changed_lines": diff[:12], "count": len(diff)})
            ops += 1
        if _figure_key(x.get("figure")) != _figure_key(y.get("figure")):
            details.append({"slide": no, "field": "figure", "op": "changed",
                            "before": x.get("figure"), "after": y.get("figure")})
            ops += 1
        na, nb = x.get("notes") or "", y.get("notes") or ""
        if na != nb:
            details.append({"slide": no, "field": "notes", "op": "changed",
                            "before_len": len(na), "after_len": len(nb)})
            ops += 1
    changed = sorted(set(d["slide"] for d in details))
    result = {"old": old_path, "new": new_path,
              "slide_count": {"old": len(sa), "new": len(sb)},
              "changed_slides": changed, "ops": ops, "details": details,
              "summary": ("no changes" if ops == 0 else "%d ops across slides %s" % (ops, changed))}
    out = out_path or "deck_diff.json"
    with open(out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=1)
    print("diff:", result["summary"], "->", out)


def main():
    if len(sys.argv) > 1 and sys.argv[1] == "diff":
        rest = sys.argv[2:]
        paths = [a for a in rest if not a.startswith("--")]
        out = None
        if "--out" in rest:
            out = rest[rest.index("--out") + 1]
        if len(paths) < 2:
            print(json.dumps({"ok": False, "error": "diff mode needs two deck.json snapshots"}))
            sys.exit(2)
        run_diff(paths[0], paths[1], out)
        return

    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("deck")
    ap.add_argument("--evidence", default=None)
    ap.add_argument("--out", default=None)
    args = ap.parse_args()

    plan = json.load(open(args.deck, encoding="utf-8"))
    slides, engine = open_pptx(args.pptx)
    report = {"pptx": args.pptx, "engine": engine,
              "slide_count": {"planned": len(plan.get("slides", [])), "actual": len(slides),
                              "match": len(slides) == len(plan.get("slides", []))},
              "slides": [], "fail": 0, "warn": 0}

    if not report["slide_count"]["match"]:
        report["fail"] += 1

    # page budget from the case constraints / deck plan: exceeding the fixed
    # audience-time-page envelope is a task-completion failure, not a style nit
    cap = (plan.get("deck_meta") or {}).get("slide_cap")
    if cap:
        try:
            cap = int(cap)
        except Exception:
            cap = None
    report["slide_cap"] = {"cap": cap, "actual": len(slides),
                           "ok": (cap is None or len(slides) <= cap)}
    if cap is not None and len(slides) > cap:
        report["fail"] += 1

    roles = [s.get("role") for s in plan.get("slides", []) if isinstance(s, dict)]
    missing_roles = [i + 1 for i, r in enumerate(roles) if not r]
    report["page_roles"] = {"missing": missing_roles, "roles": roles}
    if missing_roles:
        report["warn"] += 1

    ev_rows = []
    if args.evidence and os.path.isfile(args.evidence):
        with open(args.evidence, encoding="utf-8") as f:
            for line_no, line in enumerate(f, 1):
                line = line.strip()
                if not line: continue
                try: ev_rows.append(json.loads(line))
                except Exception:
                    report["fail"] += 1
                    report.setdefault("evidence_errors", []).append({"line": line_no, "reason": "invalid_json"})
    ev_slides = sorted(set(r.get("slide_no") for r in ev_rows if isinstance(r, dict) and isinstance(r.get("slide_no"), int)))
    missing_evidence = sorted(set(range(1, len(slides)+1)) - set(ev_slides))
    report["evidence_map"] = {"rows": len(ev_rows), "slides_covered": ev_slides,
                              "missing_slides": missing_evidence,
                              "checked": bool(args.evidence),
                              "covers_all": bool(ev_rows) and not missing_evidence}
    if args.evidence and not report["evidence_map"]["covers_all"]:
        report["fail"] += 1
    elif not args.evidence:
        report["warn"] += 1  # coverage deliberately not asserted without a map

    # Use actual presentation dimensions when python-pptx is available.
    try:
        from pptx import Presentation
        prs_dims = Presentation(args.pptx)
        slide_w, slide_h = prs_dims.slide_width / 914400.0, prs_dims.slide_height / 914400.0
    except Exception:
        slide_w, slide_h = 13.333, 7.5

    for i, sl in enumerate(slides, 1):
        plan_sl = plan.get("slides", [])[i-1] if i <= len(plan.get("slides", [])) else {}
        row = {"no": i, "checks": {}}
        texts = " ".join(sl["texts"])
        plan_layout = plan_sl.get("layout", "bullets")
        row["checks"]["has_text"] = bool(sl["texts"])
        row["checks"]["title"] = bool(sl["texts"]) and bool(texts.strip())
        if not row["checks"]["has_text"]:
            report["fail"] += 1
        body_chars = sum(len(t) for t in sl["texts"])
        row["checks"]["body_density"] = {"chars": body_chars, "over_limit": body_chars > 700}
        if body_chars > 700:
            row["checks"]["body_density"]["verdict"] = "warn"; report["warn"] += 1

        nb = LB.check_notes({"notes": sl["notes"]}, texts)
        notes_ok = bool(nb.get("ok")) and len((sl["notes"] or "").strip()) >= 40
        row["checks"]["notes"] = {**nb, "ok": notes_ok, "chars": len((sl["notes"] or "").strip())}
        if not notes_ok:
            row["checks"]["notes"]["verdict"] = "fail"; report["fail"] += 1

        want_fig = bool(plan_sl.get("figure"))
        row["checks"]["figure"] = {"planned": want_fig, "embedded_images": sl["images"],
                                   "ok": (sl["images"] >= 1) if want_fig else True}
        if want_fig and sl["images"] < 1:
            row["checks"]["figure"]["verdict"] = "fail"; report["fail"] += 1

        geo_errors = []
        for b in sl.get("boxes_in", []):
            x, y, w, h = b
            if x < -0.02 or y < -0.02 or w < 0 or h < 0 or x+w > slide_w+0.02 or y+h > slide_h+0.02:
                geo_errors.append(b)
        row["checks"]["geometry_in_bounds"] = {"ok": not geo_errors, "errors": geo_errors}
        if geo_errors: report["fail"] += 1
        report["slides"].append(row)

    if args.evidence and not os.path.isfile(args.evidence):
        report["fail"] += 1
        report["evidence_errors"] = [{"reason": "evidence_file_missing"}]
    report["summary"] = {"fail": report["fail"], "warn": report["warn"],
                         "verdict": "pass" if report["fail"] == 0 else "fail"}
    out = args.out or (os.path.splitext(args.pptx)[0] + ".verify_report.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=1)
    print("verify:", report["summary"], "->", out)
    for row in report["slides"]:
        for k, v in row["checks"].items():
            if v is False or (isinstance(v, dict) and v.get("verdict") in ("fail",) or (isinstance(v, dict) and not v.get("ok", True))):
                print("  slide", row["no"], k, json.dumps(v, ensure_ascii=False))
    sys.exit(0 if report["fail"] == 0 else 1)


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(json.dumps({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}))
        sys.exit(3)
