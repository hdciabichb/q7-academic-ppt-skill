#!/usr/bin/env python3
"""Create the result.json skeleton from case.json — contract fields, verbatim.

Why this exists: the harness requires result.json to carry every field of the
case's original `output_contract`, plus `case_id`. Transcribing field names by
hand is the single easiest way to lose the whole JSON (and the run) to a typo or
a skipped key. This script copies them mechanically and emits a machine-readable
checklist for the fill-in stage.

It also satisfies the "always leave a result.json behind" rule: run it as the
first action, so a timeout still leaves a valid, contract-complete file.

Usage:
  python result_init.py --case /input/case.json --out /app/output/result.json
  python result_init.py --case /input/case.json --out o.json --force --status partial

Exit codes: 0 ok, 2 refused (existing file looks final and no --force), 3 bad input.
"""
import argparse
import json
import os
import sys
import time

TERMINAL = {"complete", "partial", "failed"}


def load_case(path):
    with open(path, encoding="utf-8") as f:
        case = json.load(f)
    contract = case.get("output_contract")
    if not isinstance(contract, dict):
        raise SystemExit("case.json has no object `output_contract`; refusing to invent one")
    return case, contract


def build_skeleton(case, contract, status="in_progress"):
    result = {"case_id": case.get("case_id"), "status": status}
    for key in contract:                      # verbatim order, verbatim names
        result[key] = None
    result["run_stats"] = {"start_ts": int(time.time()), "end_ts": None,
                           "verify_rounds": 0, "edit_ops": 0, "trimmed_slides": 0,
                           "budget_notes": ""}
    result["uncertainty"] = []
    result["changelog"] = []
    return result


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--status", default="in_progress",
                    choices=["in_progress", "partial", "failed", "complete"])
    ap.add_argument("--force", action="store_true",
                    help="overwrite an existing result even if it looks finished")
    a = ap.parse_args()

    case, contract = load_case(a.case)

    if os.path.exists(a.out) and not a.force:
        try:
            with open(a.out, encoding="utf-8") as f:
                old = json.load(f)
        except Exception:
            old = {}
        if old.get("status") in TERMINAL:
            print(json.dumps({"ok": False, "refused": True, "path": a.out,
                              "existing_status": old.get("status"),
                              "hint": "re-run with --force to overwrite"}, ensure_ascii=False))
            raise SystemExit(2)

    result = build_skeleton(case, contract, a.status)
    outdir = os.path.dirname(os.path.abspath(a.out))
    if outdir:
        os.makedirs(outdir, exist_ok=True)
    tmp = a.out + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=1)
    os.replace(tmp, a.out)

    print(json.dumps({
        "ok": True, "path": a.out, "case_id": result["case_id"], "status": a.status,
        "contract_fields": list(contract),
        "filled_null": [k for k in contract],
        "checklist": "fill each null below with real content; keep the field names unchanged",
    }, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except Exception as e:
        print(json.dumps({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}))
        sys.exit(3)
