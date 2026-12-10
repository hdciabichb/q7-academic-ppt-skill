#!/usr/bin/env python3
"""Render PPTX to fresh PDF/PNG previews; stale outputs cannot count as success.

Order of attempts:
  1. LibreOffice (soffice) -> PDF, then pdftoppm / PyMuPDF -> PNG      status=ok
  2. LibreOffice PDF but no rasteriser                               status=pdf_only_no_png
  3. No office suite: structural render via render_fallback.py       status=layout_preview
     (a real PDF/PNG of the slide geometry, explicitly marked
      is_office_render=false — never reported as an Office export)
  4. Nothing available                                               status=no_renderer

PPTX / PDF / PNG page counts must agree; the log says which one disagreed.

Usage:
  python render_preview.py deck.pptx --outdir previews/ [--log render_log.json]
"""
import argparse
import glob
import json
import os
import shutil
import subprocess
import sys
import tempfile


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--outdir", default=None)
    ap.add_argument("--log", default=None)
    ap.add_argument("--allow-layout-fallback", action="store_true", default=True)
    ap.add_argument("--no-layout-fallback", dest="allow_layout_fallback", action="store_false")
    a = ap.parse_args()

    out = os.path.abspath(a.outdir or os.path.splitext(a.pptx)[0] + "_previews")
    os.makedirs(out, exist_ok=True)
    stem = os.path.splitext(os.path.basename(a.pptx))[0]
    for old in glob.glob(os.path.join(out, stem + ".pdf")) + glob.glob(os.path.join(out, stem + "-*.png")):
        if os.path.isfile(old):
            os.remove(old)
    if not os.path.isfile(a.pptx) or os.path.getsize(a.pptx) == 0:
        raise SystemExit("input PPTX missing or empty")

    # structural sanity before spending time on a renderer
    try:
        import zipfile
        with zipfile.ZipFile(a.pptx) as z:
            bad = z.testzip()
            if bad:
                raise ValueError("corrupt ZIP member: " + bad)
            names = z.namelist()
            if "ppt/presentation.xml" not in names:
                raise ValueError("missing ppt/presentation.xml")
            if len(names) != len(set(names)):
                raise ValueError("duplicate ZIP members (package assembled twice)")
        from pptx import Presentation
        expected = len(Presentation(a.pptx).slides)
        if expected < 1:
            raise ValueError("PPTX contains no slides")
    except Exception as e:
        raise SystemExit("invalid PPTX: " + str(e))

    log = {"pptx": os.path.abspath(a.pptx), "outdir": out, "steps": []}
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    pdf = None
    if soffice:
        with tempfile.TemporaryDirectory(prefix="q7_lo_") as profile:
            cmd = [soffice, "-env:UserInstallation=file://" + profile, "--headless",
                   "--norestore", "--convert-to", "pdf", "--outdir", out, os.path.abspath(a.pptx)]
            try:
                r = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
                candidate = os.path.join(out, stem + ".pdf")
                if r.returncode == 0 and os.path.isfile(candidate) and os.path.getsize(candidate) > 100:
                    pdf = candidate
                log["steps"].append({"step": "pdf", "renderer": "libreoffice",
                                     "returncode": r.returncode, "ok": bool(pdf),
                                     "stdout": (r.stdout or "")[-300:],
                                     "stderr": (r.stderr or "")[-300:]})
            except Exception as e:
                log["steps"].append({"step": "pdf", "renderer": "libreoffice", "ok": False, "error": str(e)})
    else:
        log["steps"].append({"step": "pdf", "renderer": "libreoffice", "ok": False,
                             "error": "renderer_not_installed"})

    pngs = []
    if pdf:
        tool = shutil.which("pdftoppm")
        if tool:
            r = subprocess.run([tool, "-png", "-r", "110", pdf, os.path.join(out, stem)],
                               capture_output=True, timeout=180)
            if r.returncode == 0:
                pngs = sorted(glob.glob(os.path.join(out, stem) + "-*.png"))
        if not pngs:
            try:
                import fitz
                doc = fitz.open(pdf)
                for i, page in enumerate(doc, 1):
                    page.get_pixmap(dpi=110).save(os.path.join(out, "%s-%03d.png" % (stem, i)))
                pngs = sorted(glob.glob(os.path.join(out, stem) + "-*.png"))
            except Exception as e:
                log["steps"].append({"step": "png", "ok": False, "error": str(e)})

    pdf_pages = None
    if pdf:
        try:
            import fitz
            pdf_pages = len(fitz.open(pdf))
        except Exception:
            pass

    if pdf:
        page_count = pdf_pages or (len(pngs) if pdf else None)
        matched = bool(pngs and (expected is None or page_count == expected == len(pngs)))
        status = "ok" if matched else "pdf_only_no_png"
        result = {"status": status, "pdf": pdf, "pngs": pngs,
                  "expected_pptx_pages": expected, "pdf_pages": pdf_pages,
                  "png_pages": len(pngs), "page_counts_match": matched,
                  "source": "libreoffice", "is_office_render": True}
    elif a.allow_layout_fallback:
        # No office suite in this container: still ship an inspectable preview,
        # clearly labelled as a structural (not Office) render.
        try:
            import render_fallback
            fb = render_fallback.render(a.pptx, out)
            page_ok = (fb["pages"] == expected == len(fb["pngs"]))
            result = {"status": "layout_preview", "pdf": fb["pdf"], "pngs": fb["pngs"],
                      "expected_pptx_pages": expected, "pdf_pages": fb["pages"],
                      "png_pages": len(fb["pngs"]), "page_counts_match": page_ok,
                      "source": fb["source"], "is_office_render": False,
                      "caveat": fb["caveat"]}
            log["steps"].append({"step": "layout_fallback", "ok": True,
                                 "renderer": "pymupdf(structural)", "stats": fb["stats"]})
        except Exception as e:
            result = {"status": "no_renderer", "pdf": None, "pngs": [],
                      "expected_pptx_pages": expected, "pdf_pages": None,
                      "png_pages": 0, "page_counts_match": False,
                      "source": None, "is_office_render": False,
                      "error": "layout fallback failed: %s" % e}
    else:
        result = {"status": "no_renderer", "pdf": None, "pngs": [], "expected_pptx_pages": expected,
                  "pdf_pages": None, "png_pages": 0, "page_counts_match": False,
                  "source": None, "is_office_render": False}

    log["result"] = result
    logpath = a.log or os.path.join(out, "render_log.json")
    with open(logpath, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=2)
    print(json.dumps({"status": result["status"], "pdf": result["pdf"],
                      "pngs": len(result["pngs"]),
                      "page_counts_match": result["page_counts_match"],
                      "source": result.get("source"),
                      "is_office_render": result.get("is_office_render"),
                      "log": logpath}, ensure_ascii=False))
    raise SystemExit(0 if result["status"] in ("ok", "layout_preview") else (2 if pdf else 3))


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(json.dumps({"status": "failed", "error": str(e)}))
        raise SystemExit(3)
