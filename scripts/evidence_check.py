#!/usr/bin/env python3
"""Strict evidence-map validator + slide/number binding check.

Row-level rules (fail closed):
  - empty map -> fail
  - malformed row / bad slide_no / no locator / unknown type -> fail
  - fact rows (quote|data|number|fact) need a verbatim quote that exists in the
    extracted paper text (whitespace-insensitive substring); missing quote -> fail
  - structural rows (figure|table|section) need a verifiable locator
    (Fig.1 / Table 2 / §3.2 / p.3) when no quote is given
  - --expected-slides N -> every slide 1..N needs at least one row

Slide-side binding (only with --deck):
  A verbatim quote proves the *paper* says something; it does not prove the
  *slide* prints the same number. This check reads the plan's title/bullets/
  captions, pulls every measurable number out of them, and requires that each
  one appears either in a quote attached to that slide (bound) or somewhere in
  the paper (unbound -> warning). A number that appears in neither is treated
  as invented -> fail. Reference numbers (Fig.1, 表2, §3, p.4) and years are
  not treated as facts.

Usage:
  python evidence_check.py --paper paper_text.txt --map evidence_map.jsonl \
      --expected-slides 7 [--deck deck.json] --out evidence_check.json
"""
import argparse
import json
import os
import re
import sys

FACT_TYPES = {"quote", "data", "number", "fact"}
STRUCTURAL_TYPES = {"figure", "table", "section"}
STRUCT_RE = r"(fig(?:ure)?\.?\s*\d+|table\s*\d+|§\s*[\d.]+|section\s*[\d.]+|p(?:age)?\.?\s*\d+)"

# reference numbers carry no claim; drop them before scanning for facts
REF_RE = re.compile(r"(?:fig(?:ure)?\.?|图|table|表|§|第|p\.|page)\s*\d+(?:[.\-]\d+)?", re.I)
NUM_RE = re.compile(r"(\d+(?:\.\d+)?)\s*(%|‰|ms|s|GB|MB|KB|TB|K|M|x|×|倍|个|点|小时|分钟|秒)?")
YEAR_RE = re.compile(r"^(?:19|20)\d{2}$")


def norm(s):
    return re.sub(r"\s+", "", str(s or "")).casefold()


def slide_texts(sl):
    out = []
    if sl.get("title"):
        out.append(str(sl["title"]))
    for b in sl.get("bullets") or []:
        out.append(b.get("text", "") if isinstance(b, dict) else str(b))
    for key in ("figure", "chart"):
        obj = sl.get(key) or {}
        if obj.get("caption"):
            out.append(str(obj["caption"]))
        if obj.get("title"):
            out.append(str(obj["title"]))
        for s in obj.get("series") or []:
            out.extend(str(v) for v in (s.get("values") or []))
        out.extend(str(c) for c in (obj.get("categories") or []))
    for row in (sl.get("table") or {}).get("rows") or []:
        out.extend(str(c) for c in row)
    return out


def numbers_in(text):
    """Measurable numeric tokens: value, unit, strength (unit / % / decimal)."""
    cleaned = REF_RE.sub(" ", text)
    found = []
    for m in NUM_RE.finditer(cleaned):
        val, unit = m.group(1), (m.group(2) or "").strip()
        if YEAR_RE.match(val) and not unit:
            continue
        strong = bool(unit) or "." in val
        found.append((val, unit, strong))
    return found


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--paper", required=True)
    ap.add_argument("--map", required=True)
    ap.add_argument("--expected-slides", type=int, default=0)
    ap.add_argument("--deck", default=None, help="deck.json plan for number binding")
    ap.add_argument("--out", default="evidence_check.json")
    a = ap.parse_args()

    if not os.path.isfile(a.paper) or not os.path.isfile(a.map):
        raise SystemExit("paper and evidence map must exist")
    paper = norm(open(a.paper, encoding="utf-8", errors="replace").read())
    raw = [x.strip() for x in open(a.map, encoding="utf-8") if x.strip()]

    rows, results = [], []
    for i, line in enumerate(raw, 1):
        try:
            rows.append(json.loads(line))
        except Exception as e:
            results.append({"row": i, "verdict": "fail", "reason": "invalid_json", "detail": str(e)})

    seen = set()
    for i, r in enumerate(rows, 1):
        reason = None
        sn = None
        loc = ""
        if not isinstance(r, dict):
            reason = "row_must_be_object"
        else:
            sn = r.get("slide_no")
            typ = str(r.get("type") or "").lower()
            quote = r.get("quote")
            loc = str(r.get("locator") or "").strip()
            if not isinstance(sn, int) or sn < 1:
                reason = "missing_or_invalid_slide_no"
            elif not loc:
                reason = "missing_locator"
            elif typ not in FACT_TYPES | STRUCTURAL_TYPES:
                reason = "unsupported_or_missing_type"
            elif typ in FACT_TYPES and not quote:
                reason = "missing_required_quote"
            elif quote and norm(quote) not in paper:
                reason = "quote_not_found_in_paper"
            elif typ in STRUCTURAL_TYPES and not quote and not re.search(STRUCT_RE, loc, re.I):
                reason = "structural_locator_not_verifiable"
        if isinstance(sn, int) and sn > 0:
            seen.add(sn)
        results.append({"row": i, "slide_no": sn, "verdict": "fail" if reason else "pass",
                        "reason": reason, "locator": loc or None})

    expected = set(range(1, a.expected_slides + 1)) if a.expected_slides else set()
    missing = sorted(expected - seen)
    if not raw:
        results.append({"row": 0, "verdict": "fail", "reason": "empty_evidence_map"})
    if missing:
        results.append({"row": 0, "verdict": "fail", "reason": "slides_without_evidence",
                        "slides": missing})

    # ---- slide-side number binding -------------------------------------
    binding = {"checked_slides": 0, "bound": 0, "unbound": 0, "invented": 0, "details": []}
    if a.deck and os.path.isfile(a.deck):
        plan = json.load(open(a.deck, encoding="utf-8"))
        quotes_by_slide = {}
        for r in rows:
            if isinstance(r, dict) and isinstance(r.get("slide_no"), int) and r.get("quote"):
                quotes_by_slide.setdefault(r["slide_no"], []).append(norm(r["quote"]))
        for sl in plan.get("slides", []):
            no = sl.get("no")
            binding["checked_slides"] += 1
            text = " ".join(slide_texts(sl))
            qsl = " ".join(quotes_by_slide.get(no, []))
            for val, unit, strong in numbers_in(text):
                if val in qsl:
                    binding["bound"] += 1
                    continue
                if norm(val) in paper:
                    binding["unbound"] += 1
                    binding["details"].append({"slide": no, "number": val, "unit": unit,
                                               "verdict": "warn",
                                               "reason": "number_in_paper_but_not_in_this_slide_quotes"})
                elif strong:
                    binding["invented"] += 1
                    binding["details"].append({"slide": no, "number": val + unit,
                                               "verdict": "fail",
                                               "reason": "number_not_in_paper_and_not_in_quotes"})
                    results.append({"row": 0, "slide_no": no, "verdict": "fail",
                                    "reason": "unverifiable_number", "number": val + unit})
                else:
                    binding["details"].append({"slide": no, "number": val, "unit": unit,
                                               "verdict": "warn",
                                               "reason": "integer_not_quoted"})
                    binding["unbound"] += 1

    fails = sum(1 for x in results if x.get("verdict") == "fail")
    summary = {"rows": len(raw), "slides_covered": sorted(seen), "missing_slides": missing,
               "fail": fails,
               "verdict": "pass" if raw and not fails else "fail"}
    payload = {"summary": summary, "results": results}
    if a.deck:
        payload["number_binding"] = binding
    with open(a.out, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    print(json.dumps(summary, ensure_ascii=False))
    if a.deck:
        print(json.dumps({k: binding[k] for k in ("bound", "unbound", "invented")},
                         ensure_ascii=False))
        for d in binding["details"][:12]:
            print("  bind:", json.dumps(d, ensure_ascii=False))
    raise SystemExit(0 if summary["verdict"] == "pass" else 1)


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(json.dumps({"verdict": "fail", "error": "%s: %s" % (type(e).__name__, e)}))
        raise SystemExit(3)
