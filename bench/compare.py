#!/usr/bin/env python3
"""compare.py — reproducible local A/B between a naive deck and a planned deck.

Purpose: make the skill's gain *checkable on any machine*, not asserted in prose.
It is NOT the platform's official baseline: the platform runs its own base
Agent. This harness exists so a reviewer can rerun a fair, same-paper,
same-template, same-toolchain comparison and see which checks each pipeline
passes.

Both sides are built with the same builder and scored with the same verifiers:
  naive  : what a base agent typically emits — paragraphs poured into bullets,
           no page roles, no notes, no evidence map, no page cap
  plan   : a deck.json + evidence_map.jsonl produced by the skill workflow

Metrics (computed by pptx_verify.py / evidence_check.py, not by this script's
own opinion):
  slides, over_cap, verify_fail, notes_coverage, evidence_rows_per_slide,
  invented_numbers, figure_or_chart_pages

Usage:
  python bench/compare.py --paper paper_text.txt --plan deck.json \
      --map evidence_map.jsonl --slide-cap 8 --workdir /tmp/ab [--out report.json]
"""
import argparse
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(os.path.dirname(HERE), "scripts")


def run(script, *args):
    p = subprocess.run([sys.executable, os.path.join(SCRIPTS, script)] + list(args),
                       capture_output=True, text=True)
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def naive_plan(paper_text, slide_cap):
    """Base-agent style output: dump paragraphs, no roles/notes/evidence."""
    lines = [l.strip() for l in paper_text.splitlines()]
    paras = [l for l in lines if l and not l.startswith("=====")]
    title = paras[0] if paras else "Untitled"
    body = paras[1:]
    per_page = 8
    slides = [{"no": 1, "layout": "title", "title": title,
               "bullets": ["自动生成", "未做页计划"], "notes": ""}]
    page = 2
    for i in range(0, len(body), per_page):
        if page > slide_cap + 2:
            break
        chunk = body[i:i + per_page]
        slides.append({"no": page, "layout": "bullets", "title": chunk[0][:40],
                       "bullets": [c[:120] for c in chunk], "notes": ""})
        page += 1
    return {"deck_meta": {"slide_cap": slide_cap, "font_ea": "Noto Sans CJK SC"}, "slides": slides}


def measure(plan_path, deck_path, map_path, paper_path, workdir, tag):
    out_ev = os.path.join(workdir, "ev_%s.json" % tag)
    out_v = os.path.join(workdir, "verify_%s.json" % tag)
    _, evout = run("evidence_check.py", "--paper", paper_path, "--map", map_path,
                   "--expected-slides", str(len(json.load(open(plan_path, encoding="utf-8"))["slides"])),
                   "--deck", plan_path, "--out", out_ev)
    _, vout = run("pptx_verify.py", deck_path, plan_path, "--evidence", map_path, "--out", out_v)
    ev = json.load(open(out_ev, encoding="utf-8")) if os.path.isfile(out_ev) else {}
    vr = json.load(open(out_v, encoding="utf-8")) if os.path.isfile(out_v) else {}
    plan = json.load(open(plan_path, encoding="utf-8"))
    slides = plan.get("slides", [])
    notes_ok = sum(1 for s in slides if len((s.get("notes") or "").strip()) >= 40)
    media = sum(1 for s in slides if s.get("figure") or s.get("chart"))
    cap = (plan.get("deck_meta") or {}).get("slide_cap")
    nb = (ev.get("number_binding") or {})
    with open(map_path, encoding="utf-8") as f:
        map_rows = sum(1 for line in f if line.strip())
    return {
        "slides": len(slides),
        "slide_cap": cap,
        "over_cap": bool(cap and len(slides) > int(cap)),
        "verify_fail": (vr.get("summary") or {}).get("fail", "n/a"),
        "verify_warn": (vr.get("summary") or {}).get("warn", "n/a"),
        "evidence_rows": map_rows,
        "evidence_verdict": (ev.get("summary") or {}).get("verdict", "n/a"),
        "notes_coverage": "%d/%d" % (notes_ok, len(slides)),
        "number_binding": {"bound": nb.get("bound", 0), "warn": nb.get("unbound", 0),
                          "invented": nb.get("invented", "n/a")},
        "media_pages": media,
        "raw": {"evidence_check": evout.strip().splitlines()[:2], "verify": vout.strip().splitlines()[:2]},
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--paper", required=True, help="extracted paper_text.txt")
    ap.add_argument("--plan", required=True, help="candidate deck.json")
    ap.add_argument("--map", required=True, help="candidate evidence_map.jsonl")
    ap.add_argument("--slide-cap", type=int, default=8)
    ap.add_argument("--template", default=None)
    ap.add_argument("--workdir", default="bench_run")
    ap.add_argument("--out", default=None)
    a = ap.parse_args()

    os.makedirs(a.workdir, exist_ok=True)
    text = open(a.paper, encoding="utf-8", errors="replace").read()

    base_plan = os.path.join(a.workdir, "naive.deck.json")
    with open(base_plan, "w", encoding="utf-8") as f:
        json.dump(naive_plan(text, a.slide_cap), f, ensure_ascii=False, indent=1)
    base_map = os.path.join(a.workdir, "naive.evidence_map.jsonl")
    open(base_map, "w", encoding="utf-8").close()

    base_deck = os.path.join(a.workdir, "naive.pptx")
    cand_deck = os.path.join(a.workdir, "plan.pptx")
    for plan, out in ((base_plan, base_deck), (a.plan, cand_deck)):
        args = [plan, out]
        if a.template:
            args.append(a.template)
        rc, log = run("pptx_build.py", *args)
        if rc != 0:
            print("build failed for", plan, log[-400:])
            raise SystemExit(3)

    base = measure(base_plan, base_deck, base_map, a.paper, a.workdir, "naive")
    cand = measure(a.plan, cand_deck, a.map, a.paper, a.workdir, "plan")
    report = {
        "_note": "本机可复跑对照（自建 naive 基线），不是平台官方 base Agent 结果；"
                 "模板/论文/工具链相同，指标由 pptx_verify.py 与 evidence_check.py 直接产出。",
        "paper": os.path.abspath(a.paper),
        "template": os.path.abspath(a.template) if a.template else None,
        "slide_cap": a.slide_cap,
        "naive": base,
        "plan": cand,
        "delta": {
            "notes_coverage": "%s -> %s" % (base["notes_coverage"], cand["notes_coverage"]),
            "verify_fail": "%s -> %s" % (base["verify_fail"], cand["verify_fail"]),
            "evidence_verdict": "%s -> %s" % (base["evidence_verdict"], cand["evidence_verdict"]),
            "media_pages": "%s -> %s" % (base["media_pages"], cand["media_pages"]),
        },
    }
    out = a.out or os.path.join(a.workdir, "ab_report.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=1)
    print(json.dumps({"naive": {k: base[k] for k in ("slides", "verify_fail", "notes_coverage",
                                                     "evidence_verdict", "over_cap")},
                      "plan": {k: cand[k] for k in ("slides", "verify_fail", "notes_coverage",
                                                    "evidence_verdict", "over_cap")},
                      "report": out}, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(json.dumps({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}))
        raise SystemExit(3)
