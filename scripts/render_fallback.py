#!/usr/bin/env python3
"""render_fallback.py — render a PPTX to PDF/PNG with PyMuPDF when no office
suite is installed.

This is NOT an Office render: it walks the shapes python-pptx can see (text
frames, pictures, tables, classic shapes), reproduces their position/size,
font size/colour and images on a page of the real slide geometry, and skips
master/layout decorations it cannot draw. It exists so that a deck produced in
a bare container still ships an inspectable PDF/PNG instead of no preview at
all, and so layout collisions (text over picture, out-of-page shapes) are
visible before export.

Every output is labelled `source="pptx_layout_renderer"` and
`is_office_render=false`; callers must pass that through to result.json
instead of claiming an Office export.

Usage:
  python render_fallback.py deck.pptx --outdir previews/ [--dpi 110]
"""
import argparse
import json
import os
import sys
import tempfile

CJK_MIN, CJK_MAX = 0x2E80, 0x9FFF
EMU_IN = 914400.0
# glyphs the Latin base-14 font lacks but the CJK font carries
SYMBOLS = "→←↑↓≤≥≈±×÷√∑∏∞‰℃"


def _is_cjk(ch):
    return CJK_MIN <= ord(ch) <= CJK_MAX


def _text_width(text, size):
    total = 0.0
    for seg, is_cjk in _segments(text):
        total += fitz_len(seg, "china-s" if is_cjk else "helv", size)
    return total


def _wrap(text, width_pt, size):
    """Greedy wrap that keeps CJK break-anywhere and Latin words intact."""
    lines, cur = [], ""
    for tok in _tokenize(text):
        cand = cur + tok
        if cur and _text_width(cand, size) > width_pt:
            lines.append(cur)
            cur = tok.lstrip() if tok.strip() else tok
        else:
            cur = cand
    if cur:
        lines.append(cur)
    return lines or [""]


def _tokenize(text):
    """Split into CJK chars (breakable) and Latin/word chunks (atomic)."""
    out, buf = [], ""
    for ch in text:
        if _is_cjk(ch) or ch in "，。、；：？！（）《》“”‘’—…":
            if buf:
                out.append(buf)
                buf = ""
            out.append(ch)
        elif ch == " ":
            if buf:
                out.append(buf)
                buf = ""
            out.append(" ")
        else:
            buf += ch
    if buf:
        out.append(buf)
    return out


def _rgb(color):
    try:
        if color is not None and color.rgb is not None:
            r = color.rgb
            return (r[0] / 255.0, r[1] / 255.0, r[2] / 255.0)
    except Exception:
        pass
    return (0, 0, 0)


def _shape_text_lines(shape):
    """Return [(text, size_pt, color, bold)] for a text frame, honouring runs."""
    out = []
    for para in shape.text_frame.paragraphs:
        runs = [r for r in para.runs if r.text]
        if not runs:
            continue
        size = None
        for r in runs:
            if r.font.size is not None:
                size = r.font.size.pt
                break
        if size is None:
            size = 18.0
        color = _rgb(runs[0].font.color)
        bold = bool(runs[0].font.bold)
        out.append(("".join(r.text for r in runs), size, color, bold))
    return out


def _draw_rich_line(page, x, y, text, size, color):
    """Draw one line, switching to a Latin base-14 font for Latin runs so ASCII
    is not rendered with full-width CJK spacing."""
    cx = x
    for seg, is_cjk in _segments(text):
        font = "china-s" if is_cjk else "helv"
        try:
            page.insert_text((cx, y), seg, fontname=font, fontsize=size, color=color,
                             render_mode=0)
            cx += fitz_len(seg, font, size)
        except Exception:
            pass
    return cx


def fitz_len(text, font, size):
    import fitz
    try:
        return fitz.get_text_length(text, fontname=font, fontsize=size)
    except Exception:
        return sum(1.0 if _is_cjk(c) else 0.55 for c in text) * size


def _segments(text):
    """Split a line into (segment, is_cjk) runs."""
    out, buf, cur = [], "", None
    for ch in text:
        kind = _is_cjk(ch) or ch in "，。、；：？！（）《》“”‘’—…" or ch in SYMBOLS
        if cur is None or kind == cur:
            buf += ch
            cur = kind
        else:
            out.append((buf, cur))
            buf, cur = ch, kind
    if buf:
        out.append((buf, cur))
    return [(s, bool(k)) for s, k in out]


def _draw_text_frame(page, shape, offset=(0, 0)):
    if not getattr(shape, "has_text_frame", False):
        return 0
    box_w = shape.width / EMU_IN * 72.0
    x = shape.left / EMU_IN * 72.0 + offset[0]
    y = shape.top / EMU_IN * 72.0 + offset[1]
    lines = _shape_text_lines(shape)
    if not lines:
        return 0
    drawn = 0
    cursor = y + 2
    for text, size, color, bold in lines:
        for ln in _wrap(text, max(8.0, box_w - 2), size):
            cursor += size * 1.22
            if cursor > page.rect.height + 2:
                break
            try:
                _draw_rich_line(page, x + 1, cursor, ln, size, color)
                drawn += 1
            except Exception:
                pass
        cursor += 4
    return drawn


def _draw_picture(page, shape, tmpdir):
    try:
        blob = shape.image.blob
        ext = shape.image.ext or "png"
        path = os.path.join(tmpdir, "img_%d.%s" % (abs(hash(blob)) % 10 ** 8, ext))
        if not os.path.exists(path):
            with open(path, "wb") as f:
                f.write(blob)
        rect = (shape.left / EMU_IN * 72.0, shape.top / EMU_IN * 72.0,
                (shape.left + shape.width) / EMU_IN * 72.0,
                (shape.top + shape.height) / EMU_IN * 72.0)
        page.insert_image(rect, filename=path, keep_proportion=False)
        return 1
    except Exception:
        return 0


def _draw_table(page, shape):
    try:
        tbl = shape.table
    except Exception:
        return 0
    x0 = shape.left / EMU_IN * 72.0
    y0 = shape.top / EMU_IN * 72.0
    w = shape.width / EMU_IN * 72.0
    h = shape.height / EMU_IN * 72.0
    nrows, ncols = len(tbl.rows), len(tbl.columns)
    if not nrows or not ncols:
        return 0
    rh, cw = h / nrows, w / ncols
    for ri in range(nrows):
        for ci in range(ncols):
            cell = tbl.cell(ri, ci)
            r = (x0 + ci * cw, y0 + ri * rh, x0 + (ci + 1) * cw, y0 + (ri + 1) * rh)
            try:
                page.draw_rect(r, color=(0.6, 0.6, 0.6), width=0.4)
            except Exception:
                pass
            tx = "".join(p.text for p in cell.text_frame.paragraphs)
            if not tx:
                continue
            size = 11.0
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    if run.font.size is not None:
                        size = run.font.size.pt
                        break
            try:
                _draw_rich_line(page, r[0] + 2, r[1] + min(rh - 2, size * 1.1), tx[:60], size,
                                (0, 0, 0))
            except Exception:
                pass
    return 1


def _draw_rect_shape(page, shape):
    try:
        if shape.fill is None or shape.fill.type is None:
            return 0
        if shape.fill.type != 1:  # solid
            return 0
        r = (shape.left / EMU_IN * 72.0, shape.top / EMU_IN * 72.0,
             (shape.left + shape.width) / EMU_IN * 72.0,
             (shape.top + shape.height) / EMU_IN * 72.0)
        page.draw_rect(r, color=None, fill=_rgb(shape.fill.fore_color), width=0)
        return 1
    except Exception:
        return 0


def _draw_chart(page, shape):
    """Approximate a native chart (bars or polyline) from its own plot data, so
    a chart page is not rendered as an empty box."""
    try:
        ch = shape.chart
    except Exception:
        return 0
    x0 = shape.left / EMU_IN * 72.0
    y0 = shape.top / EMU_IN * 72.0
    w = shape.width / EMU_IN * 72.0
    h = shape.height / EMU_IN * 72.0
    series = list(ch.series)
    plots = list(ch.plots)
    if not series or not plots:
        return 0
    try:
        cats = [str(c) for c in plots[0].categories]
    except Exception:
        cats = []
    vals = []
    for s in series:
        try:
            vals.append([float(v) if v is not None else 0.0 for v in s.values])
        except Exception:
            vals.append([])
    vals = [v for v in vals if v]
    if not vals:
        return 0
    pad_l, pad_b, pad_t, pad_r = 36, 26, 12, 8
    px, py = x0 + pad_l, y0 + pad_t
    pw, ph = max(10, w - pad_l - pad_r), max(10, h - pad_b - pad_t)
    hi = max(max(v) for v in vals) or 1.0
    hi = hi * 1.15 if hi > 0 else 1.0
    try:
        page.draw_line((px, py), (px, py + ph), color=(0.45, 0.45, 0.45), width=0.6)
        page.draw_line((px, py + ph), (px + pw, py + ph), color=(0.45, 0.45, 0.45), width=0.6)
    except Exception:
        pass
    palette = [(0.16, 0.36, 0.66), (0.85, 0.35, 0.25), (0.30, 0.62, 0.45), (0.75, 0.60, 0.20)]
    ns = len(vals)
    n = max(len(v) for v in vals)
    slot = pw / max(1, n)
    try:
        import fitz  # noqa: F401
        is_line = "LINE" in str(ch.chart_type)
    except Exception:
        is_line = False
    if is_line:
        for si, v in enumerate(vals):
            pts = []
            for i, val in enumerate(v):
                cxp = px + slot * (i + 0.5)
                cyp = py + ph - (val / hi) * ph
                pts.append((cxp, cyp))
            if len(pts) > 1:
                try:
                    page.draw_polyline(pts, color=palette[si % 4], width=1.6)
                except Exception:
                    pass
            for cxp, cyp in pts:
                try:
                    page.draw_circle((cxp, cyp), 2.0, color=palette[si % 4], fill=palette[si % 4])
                except Exception:
                    pass
    else:
        bw = slot * 0.7 / ns
        for si, v in enumerate(vals):
            for i, val in enumerate(v):
                cxp = px + slot * i + slot * 0.15 + bw * si
                bh = (val / hi) * ph
                try:
                    page.draw_rect((cxp, py + ph - bh, cxp + bw, py + ph), color=None,
                                   fill=palette[si % 4], width=0)
                except Exception:
                    pass
    # category labels
    for i, c in enumerate(cats[:n]):
        try:
            label = c[:10]
            size = 8.0
            tw = _text_width(label, size)
            _draw_rich_line(page, px + slot * i + max(0, (slot - tw) / 2), py + ph + 10,
                            label, size, (0.3, 0.3, 0.3))
        except Exception:
            pass
    return 1


def render(pptx_path, outdir, dpi=110):
    import fitz
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    os.makedirs(outdir, exist_ok=True)
    prs = Presentation(pptx_path)
    W = prs.slide_width / EMU_IN * 72.0
    H = prs.slide_height / EMU_IN * 72.0
    doc = fitz.open()
    stats = {"slides": 0, "text_lines": 0, "pictures": 0, "tables": 0, "shapes_failed": 0}
    tmpdir = tempfile.mkdtemp(prefix="q7render_")

    def walk(shapes):
        for sh in shapes:
            try:
                if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                    yield from walk(sh.shapes)
                    continue
            except Exception:
                pass
            yield sh

    for slide in prs.slides:
        page = doc.new_page(width=W, height=H)
        stats["slides"] += 1
        try:
            bg = slide.background.fill
            if bg.type == 1:
                page.draw_rect(page.rect, color=None, fill=_rgb(bg.fore_color), width=0)
        except Exception:
            pass
        for sh in walk(slide.shapes):
            try:
                if getattr(sh, "has_chart", False) and sh.has_chart:
                    stats["charts"] = stats.get("charts", 0) + _draw_chart(page, sh)
                elif getattr(sh, "has_table", False) and sh.has_table:
                    stats["tables"] += _draw_table(page, sh)
                elif getattr(sh, "image", None) is not None or sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    stats["pictures"] += _draw_picture(page, sh, tmpdir)
                else:
                    _draw_rect_shape(page, sh)
                    stats["text_lines"] += _draw_text_frame(page, sh)
            except Exception:
                stats["shapes_failed"] += 1

    pdf_path = os.path.join(outdir, os.path.splitext(os.path.basename(pptx_path))[0] + ".pdf")
    doc.save(pdf_path, deflate=True)
    pngs = []
    for i, page in enumerate(doc, 1):
        p = os.path.join(outdir, "%s-%03d.png" % (os.path.splitext(os.path.basename(pptx_path))[0], i))
        page.get_pixmap(dpi=dpi).save(p)
        pngs.append(p)
    doc.close()
    return {"pdf": pdf_path, "pngs": pngs, "pages": stats["slides"],
            "source": "pptx_layout_renderer", "is_office_render": False,
            "stats": stats,
            "caveat": "approximate layout render (no Office suite): master decorations and "
                      "unsupported shape types are omitted; use it to inspect layout, not to "
                      "verify theme fidelity"}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--outdir", default=None)
    ap.add_argument("--dpi", type=int, default=110)
    a = ap.parse_args()
    out = a.outdir or (os.path.splitext(a.pptx)[0] + "_previews")
    r = render(a.pptx, out, a.dpi)
    print(json.dumps({"status": "layout_preview", "pdf": r["pdf"], "pngs": len(r["pngs"]),
                      "pages": r["pages"], "source": r["source"]}, ensure_ascii=False))


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(json.dumps({"status": "failed", "error": "%s: %s" % (type(e).__name__, e)}))
        sys.exit(3)
