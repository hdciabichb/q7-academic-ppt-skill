#!/usr/bin/env python3
"""Run the whole post-planning chain for one case in a single command.

The harness budget is 64 model requests / 900 s for the entire run. Calling the
scripts one by one costs one request per call; this orchestrator collapses the
mechanical tail (extract -> skeleton -> build -> snapshot -> evidence -> verify
-> render -> result) into one call, so the model spends its budget on planning
and on fixing what the verifiers actually report.

It always leaves a contract-complete result.json behind, even if a later step
fails: the skeleton is written first and then filled in place.

Usage:
  python run_case.py --case /input/case.json --paper /input/paper.pdf \
      --plan /app/work/deck.json --evidence /app/work/evidence_map.jsonl \
      --outdir /app/output [--template /input/template.pptx] [--slide-cap 8]

Exit: 0 all gates pass, 1 produced but at least one gate failed, 2 fatal.
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))


def script(name):
    return os.path.join(HERE, name)


def run(step, cmd, allow_fail=False):
    t0 = time.time()
    p = subprocess.run(cmd, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    rec = {"step": step, "exit": p.returncode, "secs": round(time.time() - t0, 2),
           "ok": p.returncode == 0,
           "stdout_tail": (p.stdout or "").strip()[-1500:],
           "stderr_tail": (p.stderr or "").strip()[-1500:]}
    return rec


def last_json(text):
    """Scripts print progress lines then one JSON object per line; take the last."""
    for line in reversed([l for l in (text or "").splitlines() if l.strip()]):
        line = line.strip()
        if line.startswith("{"):
            try:
                return json.loads(line)
            except ValueError:
                continue
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--paper", required=True, help="PDF/TXT used as the evidence source")
    ap.add_argument("--plan", required=True, help="deck.json produced by the planning step")
    ap.add_argument("--evidence", help="evidence_map.jsonl (enables per-slide evidence checks)")
    ap.add_argument("--outdir", required=True)
    ap.add_argument("--template")
    ap.add_argument("--slide-cap", type=int)
    ap.add_argument("--title")
    a = ap.parse_args()

    outdir = os.path.abspath(a.outdir)
    os.makedirs(outdir, exist_ok=True)
    result_path = os.path.join(outdir, "result.json")

    with open(a.case, encoding="utf-8") as f:
        case = json.load(f)
    contract = case.get("output_contract") or {}
    with open(a.plan, encoding="utf-8") as f:
        plan = json.load(f)

    steps, notes, fatal = [], [], None
    t_start = int(time.time())

    # 0. skeleton first: a timeout from here on still leaves a valid result.json
    r = run("result_init", [sys.executable, script("result_init.py"),
                            "--case", a.case, "--out", result_path, "--force"])
    steps.append(r)
    if not r["ok"]:
        fatal = "result_init failed: %s" % r["stderr_tail"]

    # 1. extract text (+figures) — skip when the source is already plain text
    extracted = os.path.join(outdir, "extracted")
    paper_text = os.path.join(extracted, "paper_text.txt")
    if fatal is None:
        if a.paper.lower().endswith(".pdf"):
            r = run("extract_pdf", [sys.executable, script("extract_pdf.py"),
                                    a.paper, "--outdir", extracted])
            steps.append(r)
            if not r["ok"]:
                fatal = "extract_pdf failed: %s" % (r["stderr_tail"] or r["stdout_tail"])
        else:
            os.makedirs(extracted, exist_ok=True)
            shutil.copy2(a.paper, paper_text)
            steps.append({"step": "copy_text", "exit": 0, "ok": True, "secs": 0.0,
                          "stdout_tail": paper_text, "stderr_tail": ""})

    # 2. build (template honoured when given)
    deck = os.path.join(outdir, "deck.pptx")
    layout_log = os.path.join(outdir, "layout_log.json")
    if fatal is None:
        cmd = [sys.executable, script("pptx_build.py"), a.plan, deck, "--log", layout_log]
        if a.template:
            cmd.append(os.path.abspath(a.template))
        r = run("pptx_build", cmd)
        steps.append(r)
        if not r["ok"] or not os.path.isfile(deck):
            fatal = "pptx_build failed: %s" % (r["stderr_tail"] or r["stdout_tail"])

    # 3. register the as-built deck as v0001, so later edits have a real rollback point
    if fatal is None:
        r = run("snapshot", [sys.executable, script("pptx_edit.py"), deck,
                             "snapshot", "--label", "build",
                             "--versions", os.path.join(outdir, "versions.jsonl")])
        steps.append(r)
        notes.append("v0001 = as-built deck; later edits are recoverable via "
                     "pptx_edit.py rollback --to v0001")

    # 4. evidence + number binding (contract-critical: invented numbers must fail)
    ev = None
    if fatal is None and a.evidence and os.path.isfile(a.evidence):
        cmd = [sys.executable, script("evidence_check.py"),
               "--paper", paper_text, "--map", a.evidence,
               "--expected-slides", str(len(plan.get("slides", []))),
               "--deck", a.plan,
               "--out", os.path.join(outdir, "evidence_check.json")]
        r = run("evidence_check", cmd)
        steps.append(r)
        ev = last_json(r["stdout_tail"]) if not r["ok"] else None
        if not r["ok"]:
            notes.append("evidence_check FAILED (see evidence_check.json); fix the "
                         "flagged slides before re-running")

    # 5. structure / geometry / notes / cap
    verify_summary = None
    verify_ok = None
    if fatal is None:
        # argv order is [py, script, deck, plan, --out, ...]: plan is index 3.
        vcmd = [sys.executable, script("pptx_verify.py"), deck, a.plan,
                "--out", os.path.join(outdir, "verify_report.json")]
        if a.evidence:
            vcmd += ["--evidence", a.evidence]
        if a.slide_cap:
            plan_cap = os.path.join(outdir, "deck.capped.json")
            with open(plan_cap, "w", encoding="utf-8") as f:
                p2 = json.loads(json.dumps(plan))
                p2.setdefault("deck_meta", {})["slide_cap"] = a.slide_cap
                json.dump(p2, f, ensure_ascii=False)
            vcmd[3] = plan_cap
        r = run("pptx_verify", vcmd)
        steps.append(r)
        verify_ok = r["ok"]
        vpath = os.path.join(outdir, "verify_report.json")
        if os.path.isfile(vpath):
            with open(vpath, encoding="utf-8") as f:
                vr = json.load(f)
            verify_summary = {"fail": vr.get("fail"), "warn": vr.get("warn"),
                              "slide_count": vr.get("slide_count"),
                              "slide_cap": vr.get("slide_cap")}
        if not verify_ok:
            notes.append("pptx_verify FAILED: see verify_report.json (geometry/notes/cap)")

    # 6. real preview (Office export when available, structural otherwise)
    render = None
    if fatal is None:
        r = run("render_preview", [sys.executable, script("render_preview.py"), deck,
                                   "--outdir", os.path.join(outdir, "previews")])
        steps.append(r)
        render = last_json(r["stdout_tail"])
        if render and not render.get("is_office_render", True):
            notes.append("preview is a structural layout preview (is_office_render=false); "
                         "record that in result.uncertainty")

    # 7. fill the skeleton in place (status is decided by the gates further down)
    try:
        with open(result_path, encoding="utf-8") as f:
            res = json.load(f)
    except Exception:
        res = {"case_id": case.get("case_id")}

    def put(key, value):
        if key in contract or key in res:
            res[key] = value

    put("deck_file", "deck.pptx")
    put("evidence", "evidence_map.jsonl" if a.evidence else None)
    put("summary", a.title or (plan.get("deck_meta", {}) or {}).get(
        "summary", "从论文/科研材料生成的学术汇报稿"))
    res["case_id"] = case.get("case_id")
    res["deck"] = {"file": "deck.pptx", "slides": len(plan.get("slides", [])),
                   "builder": "python-pptx" if os.path.isfile(deck) else "unavailable",
                   "page_plan_summary": " / ".join(
                       "%s%s" % (s.get("no"), s.get("role") or s.get("layout"))
                       for s in plan.get("slides", [])),
                   "versions": ["versions.jsonl"]}
    res["slides"] = [{k: s.get(k) for k in
                      ("no", "role", "layout", "title", "bullets", "figure",
                       "chart", "notes", "evidence")} for s in plan.get("slides", [])]
    res["render"] = ({"pdf": (render or {}).get("pdf"), "previews": "previews/",
                      "status": (render or {}).get("status"),
                      "source": (render or {}).get("source"),
                      "is_office_render": (render or {}).get("is_office_render"),
                      "page_counts_match": (render or {}).get("page_counts_match"),
                      "caveat": (render or {}).get("caveat")}
                     if render else {"status": "not_run"})
    res["verification"] = {"layout_log": "layout_log.json" if os.path.isfile(layout_log) else None,
                           "verify_report": "verify_report.json" if verify_summary else None,
                           "evidence_check": "evidence_check.json" if a.evidence else None,
                           "verify_summary": verify_summary}
    if ev:
        res["verification"]["evidence_summary"] = ev
    res["run_stats"] = {"start_ts": t_start, "end_ts": int(time.time()),
                        "verify_rounds": 1,
                        "edit_ops": 0, "trimmed_slides": 0,
                        "budget_notes": "single run_case.py pass; %d sub-steps" % len(steps)}
    existing_unc = res.get("uncertainty") or []
    res["uncertainty"] = list(dict.fromkeys(existing_unc + notes))
    res["changelog"] = (res.get("changelog") or []) + \
        ["run_case: build -> snapshot v0001 -> evidence -> verify -> render"]
    with open(result_path, "w", encoding="utf-8") as f:
        json.dump(res, f, ensure_ascii=False, indent=1)

    unfilled = [k for k in contract if res.get(k) is None]
    evidence_ok = (not a.evidence) or (ev is None and any(
        s["step"] == "evidence_check" and s["ok"] for s in steps))
    gates = {"build": os.path.isfile(deck),
             "evidence": evidence_ok,
             "verify": verify_ok is True and (verify_summary or {}).get("fail") == 0,
             "render": bool(render) and render.get("status") in ("ok", "layout_preview")}
    failed_gates = [k for k, v in gates.items() if not v]
    # Never claim "complete" while a gate is red: the rules require the finished
    # / unfinished boundary to be stated honestly.
    if fatal is None and not failed_gates and not unfilled:
        status = "complete"
    else:
        status = "partial"
    res["status"] = status
    if failed_gates or unfilled:
        lim = res.get("limitations") or []
        if failed_gates:
            lim.append("gates not met: %s" % ", ".join(failed_gates))
        if unfilled:
            lim.append("contract fields still null: %s" % ", ".join(unfilled))
        res["limitations"] = lim
    if fatal:
        res["errors"] = [fatal]
    with open(result_path, "w", encoding="utf-8") as f:
        json.dump(res, f, ensure_ascii=False, indent=1)

    report = {"ok": fatal is None and not failed_gates,
              "outdir": outdir, "result": result_path, "status": status,
              "gates": gates, "fatal": fatal,
              "unfilled_contract_fields": unfilled,
              "fill_these_now": unfilled,
              "steps": steps, "notes": notes,
              "next": ("on any red gate: read evidence_check.json / verify_report.json, "
                       "fix the plan or use pptx_edit.py, then re-run this command")}
    print(json.dumps(report, ensure_ascii=False, indent=1))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except Exception as e:
        print(json.dumps({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}))
        sys.exit(2)
