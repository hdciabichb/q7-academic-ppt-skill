#!/usr/bin/env python3
"""extract_pdf.py — pull text and figure images out of a paper PDF.

Outputs (into --outdir):
  paper_text.txt      full text, one section per page separated by
                      "===== PAGE n =====" markers (page numbers = evidence anchors)
  figures/fig_p{page}_{i}.png   embedded raster images >= --min-size px
  figures/page_p{n}.png         whole-page renders (bitmap/vector figures)
  figures/manifest.json         what was found: per-page image count/sizes,
                      whether the PDF looks scanned (needs OCR), etc.

Strategy:
  1. PyMuPDF (fitz) if importable — text + embedded images + page renders
  2. pdftotext (poppler) fallback for text (page markers injected from \f)
  3. If neither: honest failure (exit 4), no fake text.

`paper_text.txt` is written by whichever extractor succeeded; evidence
locators like "p.3" / "Fig.1 p.3" are only auditable if that file exists.

Bitmap data cannot be read as numbers: when the body mentions more figure
callouts than were embedded, or --render-pages is given, whole pages are
rendered to figures/page_p{N}.png and cited with figure_mode="page_render".

Usage: python extract_pdf.py paper.pdf --outdir extracted/ [--render-pages auto|all|none]
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys

MIN_SIZE_DEFAULT = 180

FIG_CALLOUT = re.compile(r"(?:fig(?:ure)?\.?\s*\d+|图\s*\d+)", re.I)


def _write_text(outdir, text_parts):
    path = os.path.join(outdir, "paper_text.txt")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(text_parts))
    return path


def extract_with_fitz(pdf, outdir, min_size, render_pages="auto"):
    import fitz
    doc = fitz.open(pdf)
    text_parts = []
    manifest_pages = []
    figures_dir = os.path.join(outdir, "figures")
    os.makedirs(figures_dir, exist_ok=True)
    fig_count = 0
    page_texts = []
    for pno, page in enumerate(doc, start=1):
        page_text = page.get_text("text")
        page_texts.append(page_text)
        text_parts.append("===== PAGE %d =====" % pno)
        text_parts.append(page_text)
        imgs = []
        for i, info in enumerate(page.get_images(full=True), start=1):
            xref = info[0]
            try:
                pix = fitz.Pixmap(doc, xref)
                if pix.width < min_size or pix.height < min_size:
                    continue
                if pix.n - pix.alpha > 3:
                    pix = fitz.Pixmap(fitz.csRGB, pix)
                fig_count += 1
                fname = "fig_p%d_%d.png" % (pno, i)
                pix.save(os.path.join(figures_dir, fname))
                imgs.append({"file": "figures/" + fname, "w": pix.width, "h": pix.height,
                             "page": pno})
            except Exception:
                continue
        imgs.sort(key=lambda d: -(d["w"] * d["h"]))
        manifest_pages.append({"page": pno, "chars": len(page_text), "images": imgs})

    # whole-page renders: the only honest way to cite a figure whose pixels are
    # not a separable embedded image (vector art, multi-panel, broken xref)
    full_text = "\n".join(page_texts)
    callouts = len(set(FIG_CALLOUT.findall(full_text)))
    want_pages = []
    if render_pages == "all":
        want_pages = list(range(1, doc.page_count + 1))
    elif render_pages == "auto" and callouts > fig_count:
        for pno, txt in enumerate(page_texts, start=1):
            if FIG_CALLOUT.search(txt):
                want_pages.append(pno)
    rendered = []
    for pno in want_pages:
        try:
            page = doc[pno - 1]
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
            fname = "page_p%d.png" % pno
            pix.save(os.path.join(figures_dir, fname))
            rendered.append({"file": "figures/" + fname, "page": pno,
                             "w": pix.width, "h": pix.height})
        except Exception:
            continue

    _write_text(outdir, text_parts)

    scanned = doc.page_count > 0 and all(p["chars"] < 40 for p in manifest_pages)
    ocr_status = "not_needed"
    if scanned:
        ocr_parts = []
        try:
            import pytesseract
            from PIL import Image
            for pno, page in enumerate(doc, start=1):
                pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                image = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                ocr_parts.extend(["===== PAGE %d (OCR) =====" % pno, pytesseract.image_to_string(image)])
            ocr_text = "\n".join(ocr_parts)
            if len(ocr_text.strip()) >= 40:
                _write_text(outdir, ocr_parts)
                ocr_status = "pytesseract"
            else:
                ocr_status = "ocr_empty_or_low_confidence"
        except Exception as e:
            ocr_status = "unavailable: %s" % str(e)[:180]
    manifest = {
        "tool": "pymupdf",
        "pages": doc.page_count,
        "text_file": "paper_text.txt",
        "pages_meta": manifest_pages,
        "figures_total": fig_count,
        "figure_callouts": callouts,
        "page_renders": rendered,
        "scanned": scanned,
        "ocr_status": ocr_status,
    }
    doc.close()
    return manifest


def extract_with_pdftotext(pdf, outdir):
    pt = shutil.which("pdftotext")
    if not pt:
        return None
    txt_out = os.path.join(outdir, "paper_text.txt")
    r = subprocess.run([pt, "-layout", pdf, txt_out], capture_output=True, timeout=120)
    if r.returncode != 0 or not os.path.exists(txt_out):
        return None
    with open(txt_out, encoding="utf-8", errors="replace") as f:
        content = f.read()
    # poppler separates pages with \f; convert to the PAGE anchors the fitz path
    # writes so "p.3" locators stay valid whichever extractor ran
    raw_pages = content.split("\f")
    while raw_pages and not raw_pages[-1].strip():
        raw_pages.pop()
    parts = []
    for i, pg in enumerate(raw_pages, start=1):
        parts.extend(["===== PAGE %d =====" % i, pg])
    _write_text(outdir, parts)
    return {"tool": "pdftotext", "pages": max(1, len(raw_pages)), "text_file": "paper_text.txt",
            "pages_meta": [], "figures_total": 0,
            "figure_callouts": len(set(FIG_CALLOUT.findall(content))),
            "page_renders": [],
            "scanned": len(content.strip()) < 60,
            "note": "no figure extraction without PyMuPDF; render pages instead"}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf")
    ap.add_argument("--outdir", default="extracted")
    ap.add_argument("--min-size", type=int, default=MIN_SIZE_DEFAULT)
    ap.add_argument("--render-pages", choices=["auto", "all", "none"], default="auto",
                    help="auto: render figure pages when embeddings are fewer than callouts")
    args = ap.parse_args()

    if not os.path.isfile(args.pdf):
        print(json.dumps({"ok": False, "error": "pdf not found: %s" % args.pdf}, ensure_ascii=False))
        sys.exit(4)
    os.makedirs(args.outdir, exist_ok=True)
    meta = None
    err = None
    try:
        meta = extract_with_fitz(args.pdf, args.outdir, args.min_size, args.render_pages)
    except Exception as e:
        err = "fitz failed: %s" % e
        try:
            meta = extract_with_pdftotext(args.pdf, args.outdir)
        except Exception as e2:
            err += " | pdftotext failed: %s" % e2
    if meta is None:
        print(json.dumps({"ok": False, "error": err or "no extractor available"}, ensure_ascii=False))
        sys.exit(4)

    text_path = os.path.join(args.outdir, "paper_text.txt")
    if not os.path.isfile(text_path) or os.path.getsize(text_path) == 0:
        meta["warning"] = "paper_text.txt empty; evidence quotes cannot be checked"
    with open(os.path.join(args.outdir, "manifest.json"), "w", encoding="utf-8") as f:
        json.dump({"ok": True, **meta}, f, ensure_ascii=False, indent=1)
    print(json.dumps({"ok": True, "tool": meta["tool"], "pages": meta["pages"],
                      "figures": meta["figures_total"],
                      "page_renders": len(meta.get("page_renders") or []),
                      "text_file": text_path,
                      "scanned": meta["scanned"],
                      "outdir": args.outdir}, ensure_ascii=False))


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(json.dumps({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}))
        sys.exit(3)
