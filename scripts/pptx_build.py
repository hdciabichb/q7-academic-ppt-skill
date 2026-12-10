#!/usr/bin/env python3
"""pptx_build.py — deck.json -> deck.pptx with pre-flight layout budget.

Preferred path: python-pptx (better fidelity, template inheritance).
Fallback path: pptx_minimal (pure stdlib, always works offline).

Usage:
  python pptx_build.py deck.json out.pptx [template.pptx] [--log layout_log.json]

Behavior:
  1. Runs layout_budget on every slide; shrinks fonts along the ladder or
     flags "trim" when even the floor size overflows.
  2. If a template is given AND python-pptx is available, strips the template's
     own sample slides (relationship and part both dropped, so the package
     stays valid) and builds content pages on its real layouts. Placeholder
     text inherits master fonts/colors/sizes; geometry is scaled to the
     template's actual slide size (4:3, 16:9, A4 ...) instead of assuming 16:9.
  3. Charts declared in the plan (`chart`) become native, editable PowerPoint
     charts bound to the numbers given in the plan, so a data table can be
     redrawn without inventing a curve.
  4. Writes layout_log.json recording every size decision (auditable).
"""
import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import layout_budget as LB  # noqa: E402

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    HAVE_PPTX = True
except Exception:
    HAVE_PPTX = False

# design canvas the built-in standalone theme is drawn for
BASE_W, BASE_H = 13.333, 7.5


def _layout_catalog(prs):
    """Map layout name + its placeholder types for template slot filling."""
    from pptx.oxml.ns import qn
    cat = []
    for lay in prs.slide_layouts:
        phs = []
        try:
            for ph in lay.placeholders:
                el = ph._element
                pe = el.find(qn("p:nvSpPr") + "/" + qn("p:nvPr") + "/" + qn("p:ph"))
                ptype = pe.get("type") if pe is not None else None
                phs.append({"idx": ph.placeholder_format.idx, "type": ptype or "body",
                            "name": ph.name})
        except Exception:
            pass
        cat.append({"layout": lay, "name": lay.name, "placeholders": phs})
    return cat


def _pick_template_layout(cat, want):
    """Keyword mapping deck layout -> template layout object (best match)."""
    keymap = {
        "title": ("title slide", "标题幻灯片", "title", "标题"),
        "closing": ("title slide", "thank", "title", "标题"),
        "section": ("section header", "节标题", "title", "标题"),
        "bullets": ("title and content", "标题和内容", "1 title and content", "title only", "标题"),
        "bullets+figure": ("two content", "两栏内容", "title and content", "title only", "标题"),
        "two-col": ("two content", "两栏内容", "two content", "title only"),
        "table": ("title only", "仅标题", "title and content", "blank"),
        "figure": ("title only", "仅标题", "picture", "title and content", "blank"),
        "chart": ("title only", "仅标题", "title and content", "blank"),
        "blank": ("blank", "空白"),
    }
    keys = keymap.get(want, keymap["bullets"])
    lowered = [(k["name"].lower(), k) for k in cat]
    for key in keys:
        for name, entry in lowered:
            if key.lower() in name:
                return entry
    # fallback: layout with a title placeholder, else blank-ish last layout
    for name, entry in lowered:
        if any(p["type"] in ("title", "ctrTitle") for p in entry["placeholders"]):
            return entry
    return cat[-1] if cat else None


def _fill_placeholder(ph, text, size=None, bold=None, italic=None, color=None,
                      latin=None, ea=None, clear=True):
    """Fill a placeholder with text. Style arguments are optional: when omitted
    (template mode) the runs inherit the master/layout formatting untouched, so
    theme fonts, colors and sizes are preserved."""
    tf = ph.text_frame
    if clear:
        tf.clear()
    lines = text if isinstance(text, list) else [text]
    first = True
    for line in lines:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        r = p.add_run()
        r.text = str(line)
        if size is not None:
            r.font.size = Pt(size)
        if bold is not None:
            r.font.bold = bold
        if italic is not None:
            r.font.italic = italic
        if color is not None:
            r.font.color.rgb = color
        if latin:
            r.font.name = latin
        if ea:
            try:
                rPr = r._r.get_or_add_rPr()
                from pptx.oxml.ns import qn
                ea_el = rPr.find(qn("a:ea"))
                if ea_el is None:
                    ea_el = rPr.makeelement(qn("a:ea"), {})
                    rPr.append(ea_el)
                ea_el.set("typeface", ea)
            except Exception:
                pass


def _detect_cjk_font(preferred):
    """Ensure the East-Asian font exists on this system (fc-list). Unknown
    environment -> keep preferred (no substitution). Returns (font, families)."""
    import shutil
    import subprocess
    if not shutil.which("fc-list"):
        return preferred, None
    try:
        out = subprocess.run(["fc-list", ":lang=zh", "family"],
                             capture_output=True, text=True, timeout=10).stdout
        fams = sorted({x.strip() for x in out.splitlines() if x.strip()})
    except Exception:
        return preferred, None
    if not fams:
        return preferred, []
    if preferred in fams:
        return preferred, fams
    # a "Noto Sans CJK*" family satisfies a preferred "Noto Sans CJK*" name
    if "Noto Sans CJK" in preferred and any("Noto Sans CJK" in f for f in fams):
        return preferred, fams

    def score(f):
        low = f.lower()
        s = 0
        if "noto" in low or "source han" in low:
            s += 100
        if "wenquanyi" in low:
            s += 80
        if "sung" in low or "song" in low or "宋" in f or "uming" in low:
            s += 50
        if "sc" in low or "gb" in low or "简" in f or "cn" in low:
            s += 30
        if "kaiti" in low or "楷" in f:
            s -= 40
        if "big5" in low or "hk" in low or "tw" in low:
            s -= 20
        return s

    return max(fams, key=score), fams


def _strip_sample_slides(prs):
    """Remove a template's own slides WITHOUT leaving orphan parts.

    Dropping only the <p:sldId> leaves the slide part in the package, so the
    first newly added slide is written again as slide1.xml and the saved file
    contains duplicate zip entries (PowerPoint asks to repair the file).
    Dropping the relationship too frees the part name."""
    failed = 0
    for sldId in list(prs.slides._sldIdLst):
        rId = sldId.rId
        prs.slides._sldIdLst.remove(sldId)
        try:
            prs.part.drop_rel(rId)
        except Exception:
            failed += 1
    return failed


def build_with_pythonpptx(spec, out_path, template_path=None, log=None):
    prs = Presentation(template_path) if template_path else Presentation()
    if template_path:
        # A supplied template is a design/master source, not a content deck.
        _strip_sample_slides(prs)
    else:
        prs.slide_width = Inches(BASE_W)
        prs.slide_height = Inches(BASE_H)

    # laid out on the 13.333x7.5 design canvas, then scaled to the real slide
    # size, so 4:3 / A4 templates are not overflowed
    SW = prs.slide_width / 914400.0
    SH = prs.slide_height / 914400.0
    sx, sy = SW / BASE_W, SH / BASE_H

    def X(v):
        return v * sx

    def Y(v):
        return v * sy

    blank = None
    try:
        for lay in prs.slide_layouts:
            if lay.name.lower() in ("blank", "空白"):
                blank = lay
                break
        if blank is None:
            blank = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]
    except Exception:
        blank = prs.slide_layouts[-1]
    catalog = _layout_catalog(prs) if template_path else []

    DARK = RGBColor(0x2B, 0x3A, 0x55)
    BODY = RGBColor(0x1A, 0x1A, 0x1A)
    GREY = RGBColor(0x55, 0x55, 0x55)
    META = RGBColor(0x80, 0x80, 0x80)
    BLUE = RGBColor(0x2B, 0x5B, 0xA8)

    def set_font(run, size, bold=False, italic=False, color=BODY, latin=None, ea=None):
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color
        if latin:
            run.font.name = latin
        if ea:
            try:
                rPr = run._r.get_or_add_rPr()
                from pptx.oxml.ns import qn
                ea_el = rPr.find(qn("a:ea"))
                if ea_el is None:
                    ea_el = rPr.makeelement(qn("a:ea"), {})
                    rPr.append(ea_el)
                ea_el.set("typeface", ea)
            except Exception:
                pass

    def add_text(slide, x, y, w, h, wrap_text=True):
        tb = slide.shapes.add_textbox(Inches(X(x)), Inches(Y(y)), Inches(X(w)), Inches(Y(h)))
        tf = tb.text_frame
        tf.word_wrap = wrap_text
        try:
            tf.auto_size = None
        except Exception:
            pass
        return tb, tf

    def para(tf, text, size, bullet=False, bold=False, italic=False, color=BODY,
             align=None, first=False, latin=None, ea=None):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        if align:
            p.alignment = align
        try:
            p.space_after = Pt(6)
        except Exception:
            pass
        r = p.add_run()
        r.text = str(text)
        set_font(r, size, bold, italic, color, latin, ea)
        return p

    def _ph_by_type(placeholder_list, *types):
        for ph in placeholder_list:
            el = ph._element
            from pptx.oxml.ns import qn
            pe = el.find(qn("p:nvSpPr") + "/" + qn("p:nvPr") + "/" + qn("p:ph"))
            pt = (pe.get("type") if pe is not None else None) or "body"
            if pt in types:
                return ph
        return None

    def add_chart(slide, ch, x, y, w, h):
        """Native editable chart bound to explicit numbers from the plan."""
        from pptx.chart.data import CategoryChartData
        from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
        kinds = {
            "bar": XL_CHART_TYPE.BAR_CLUSTERED,
            "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
            "line": XL_CHART_TYPE.LINE_MARKERS,
            "pie": XL_CHART_TYPE.PIE,
        }
        cd = CategoryChartData()
        cd.categories = [str(c) for c in (ch.get("categories") or [])]
        for s in ch.get("series") or []:
            cd.add_series(str(s.get("name", "series")), [float(v) for v in s.get("values") or []])
        gframe = slide.shapes.add_chart(kinds.get(ch.get("type", "column"), kinds["column"]),
                                        Inches(X(x)), Inches(Y(y)), Inches(X(w)), Inches(Y(h)), cd)
        chart = gframe.chart
        try:
            chart.has_title = bool(ch.get("title"))
            if ch.get("title"):
                chart.chart_title.text_frame.text = ch["title"]
            chart.has_legend = len(ch.get("series") or []) > 1
            if chart.has_legend:
                chart.legend.position = XL_LEGEND_POSITION.BOTTOM
                chart.legend.include_in_layout = False
            if ch.get("axis_title"):
                chart.value_axis.has_title = True
                chart.value_axis.axis_title.text_frame.text = ch["axis_title"]
        except Exception:
            pass
        if ch.get("caption"):
            _, ctf = add_text(slide, x, min(y + h + 0.08, 6.9), w, 0.5)
            para(ctf, ch["caption"], 10, italic=True, color=GREY, first=True, latin=latin, ea=ea)
        return gframe

    meta = spec.get("deck_meta", {})
    latin = meta.get("font_latin", "Arial")
    ea = meta.get("font_ea", "Noto Sans CJK SC")
    slide_cap = meta.get("slide_cap")
    n_slides = len(spec.get("slides", []))

    for idx, sl in enumerate(spec.get("slides", []), start=1):
        layout = sl.get("layout", "bullets")
        tsize = sl.get("title_size", 28)
        bsize = sl.get("body_size", 22) or 22
        tentry = _pick_template_layout(catalog, layout) if catalog else None
        slide = prs.slides.add_slide(tentry["layout"] if tentry else blank)
        used_phs = []
        inherit = "standalone"
        title_ph = body_ph = None
        if tentry is not None:
            phs = list(slide.placeholders)
            title_ph = _ph_by_type(phs, "title", "ctrTitle")
            body_ph = _ph_by_type(phs, "body", "subTitle", "objText")
            inherit = "real" if (title_ph is not None or body_ph is not None) else "standalone"
            if title_ph is not None:
                used_phs.append(title_ph.placeholder_format.idx)
            if body_ph is not None:
                used_phs.append(body_ph.placeholder_format.idx)
        if log is not None:
            entry = next((e for e in (log.get("slides") or []) if e.get("no") == idx), None)
            if entry is None:
                entry = {"no": idx}
                log.setdefault("slides", []).append(entry)
            entry.update({"template_layout": tentry["name"] if tentry else None,
                          "placeholders_used": used_phs, "inheritance": inherit})

        # page number: standalone path only (template masters usually carry their own)
        if inherit == "standalone":
            _, tf = add_text(slide, 12.4, 7.05, 0.7, 0.35, wrap_text=False)
            para(tf, str(idx), 10, color=META, align=PP_ALIGN.RIGHT, first=True, latin=latin, ea=ea)

        if layout in ("title", "closing"):
            if title_ph is not None:
                # template mode: inherit master/layout fonts, colors and sizes
                _fill_placeholder(title_ph, sl.get("title", ""))
            else:
                _, tf = add_text(slide, 1.0, 2.7, 11.33, 1.3)
                para(tf, sl.get("title", ""), tsize + 8, bold=True, color=DARK,
                     align=PP_ALIGN.CENTER, first=True, latin=latin, ea=ea)
            sub = sl.get("subtitle") or sl.get("bullets")
            if sub:
                lines = sub if isinstance(sub, list) else [sub]
                lines = [b.get("text", "") if isinstance(b, dict) else str(b) for b in lines]
                if body_ph is not None:
                    _fill_placeholder(body_ph, lines)
                else:
                    _, tf = add_text(slide, 1.0, 4.0, 11.33, 1.4)
                    for i, line in enumerate(lines):
                        para(tf, line, 16, color=GREY, align=PP_ALIGN.CENTER,
                             first=(i == 0), latin=latin, ea=ea)
        elif layout == "section":
            if title_ph is not None:
                _fill_placeholder(title_ph, sl.get("title", ""))
            else:
                _, tf = add_text(slide, 1.0, 3.0, 11.33, 1.5)
                para(tf, sl.get("title", ""), 34, bold=True, color=BLUE,
                     align=PP_ALIGN.CENTER, first=True, latin=latin, ea=ea)
        else:
            if title_ph is not None:
                _fill_placeholder(title_ph, sl.get("title", ""))
            else:
                _, tf = add_text(slide, 0.6, 0.35, 12.13, 0.9)
                para(tf, sl.get("title", ""), tsize, bold=True, color=DARK, first=True, latin=latin, ea=ea)
                try:  # a restrained accent rule: standalone theme only, never on a template
                    from pptx.enum.shapes import MSO_SHAPE
                    rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(X(0.62)),
                                                  Inches(Y(1.18)), Inches(X(1.1)), Inches(Y(0.05)))
                    rule.fill.solid()
                    rule.fill.fore_color.rgb = BLUE
                    rule.line.fill.background()
                    rule.shadow.inherit = False
                except Exception:
                    pass

            fig = sl.get("figure")
            ch = sl.get("chart")
            body_w = 12.13
            if fig and fig.get("path") and os.path.exists(fig["path"]):
                # full-bleed only when the page has no body text, otherwise the
                # figure takes the right column and text keeps the left one
                if layout == "figure" and not sl.get("bullets"):
                    bx, by, bw, bh = 1.2, 1.35, 10.9, 5.0
                else:
                    bx, by, bw, bh = 8.35, 1.45, 4.35, 4.6
                    body_w = 7.5
                try:
                    # contain-fit: uses PIL when available, else the declared box
                    try:
                        from PIL import Image
                        with Image.open(fig["path"]) as im:
                            iw, ih = im.size
                        scale = min(bw / (iw / 96.0), bh / (ih / 96.0))
                        w_in, h_in = iw / 96.0 * scale, ih / 96.0 * scale
                    except Exception:
                        w_in, h_in = bw, bh
                    px = bx + (bw - w_in) / 2
                    py = by + (bh - h_in) / 2
                    slide.shapes.add_picture(fig["path"], Inches(X(px)), Inches(Y(py)),
                                             Inches(X(w_in)), Inches(Y(h_in)))
                    if fig.get("caption"):
                        # caption hugs the actual image bottom, not the slot bottom
                        cy = min(py + h_in + 0.06, 6.9)
                        _, ctf = add_text(slide, bx, cy, bw, 0.5)
                        para(ctf, fig["caption"], 10, italic=True, color=GREY,
                             align=PP_ALIGN.CENTER if layout == "figure" else None,
                             first=True, latin=latin, ea=ea)
                except Exception as e:
                    if log is not None:
                        log.setdefault("warnings", []).append(
                            {"slide": idx, "issue": "figure_embed_failed", "detail": str(e)})
            elif fig and fig.get("path"):
                if log is not None:
                    log.setdefault("warnings", []).append(
                        {"slide": idx, "issue": "figure_missing", "detail": fig["path"]})

            if ch:
                if layout in ("figure", "chart") and not sl.get("bullets"):
                    cx, cyy, cw, chh = 1.2, 1.35, 10.9, 5.0
                else:
                    cx, cyy, cw, chh = 7.9, 1.5, 4.9, 4.5
                    body_w = 7.2
                try:
                    add_chart(slide, ch, cx, cyy, cw, chh)
                    if log is not None:
                        log.setdefault("charts", []).append(
                            {"slide": idx, "type": ch.get("type", "column"),
                             "series": len(ch.get("series") or []),
                             "source": ch.get("source")})
                except Exception as e:
                    if log is not None:
                        log.setdefault("warnings", []).append(
                            {"slide": idx, "issue": "chart_failed", "detail": str(e)})

            if layout == "table":
                rows = sl.get("table", {}).get("rows") or sl.get("rows") or []
                if rows:
                    nrows, ncols = len(rows), max(len(r) for r in rows)
                    gt = slide.shapes.add_table(nrows, ncols, Inches(X(0.7)), Inches(Y(1.5)),
                                                Inches(X(11.9)),
                                                Inches(Y(min(0.5 * nrows, 5.2)))).table
                    for ri, row in enumerate(rows):
                        for ci in range(ncols):
                            cell = gt.cell(ri, ci)
                            cell.text = str(row[ci]) if ci < len(row) else ""
                            for p in cell.text_frame.paragraphs:
                                for r in p.runs:
                                    set_font(r, sl.get("body_size", 13), bold=(ri == 0))
            elif layout == "two-col":
                cols = sl.get("columns", [[], []])[:2]
                colw = 5.85
                for ci, col in enumerate(cols):
                    _, ctf = add_text(slide, 0.6 + ci * (colw + 0.35), 1.45, colw, 5.3)
                    for i, b in enumerate(col):
                        t = b.get("text", "") if isinstance(b, dict) else str(b)
                        para(ctf, "• " + t if not t.startswith("• ") else t,
                             bsize, first=(i == 0), latin=latin, ea=ea)
            elif layout in ("figure", "chart") and not sl.get("bullets"):
                pass  # full-bleed media page, no body text
            else:
                if body_ph is not None and layout != "bullets+figure":
                    # template mode: the layout already supplies bullets from the
                    # master bodyStyle, so no manual "• " prefix (would double it)
                    _fill_placeholder(body_ph, [b.get("text", "") if isinstance(b, dict) else str(b)
                                                for b in sl.get("bullets", [])])
                else:
                    _, btf = add_text(slide, 0.6, 1.45, body_w, 5.3)
                    bullets = sl.get("bullets", [])
                    for i, b in enumerate(bullets):
                        if isinstance(b, dict):
                            para(btf, b.get("text", ""), b.get("size", bsize),
                                 bold=b.get("bold", False), color=b.get("color", BODY),
                                 first=(i == 0), latin=latin, ea=ea)
                        else:
                            para(btf, b, bsize, first=(i == 0), latin=latin, ea=ea)
        if sl.get("notes"):
            slide.notes_slide.notes_text_frame.text = sl["notes"]

    prs.save(out_path)
    if log is not None:
        log["slide_size_in"] = [round(SW, 3), round(SH, 3)]
        if slide_cap and n_slides > int(slide_cap):
            log["warnings"].append({"issue": "slide_cap_exceeded",
                                    "detail": "%d slides > cap %s; merge or drop method/backup pages"
                                              % (n_slides, slide_cap)})
    return out_path


def build_fallback(spec, out_path):
    import pptx_minimal
    return pptx_minimal.build(spec, out_path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("out")
    ap.add_argument("template", nargs="?", default=None)
    ap.add_argument("--master", default=None,
                    help="template to inherit master/theme/layouts from (alias of positional template)")
    ap.add_argument("--log", default=None)
    args = ap.parse_args()

    with open(args.deck, "r", encoding="utf-8") as f:
        spec = json.load(f)
    outdir = os.path.dirname(os.path.abspath(args.out))
    os.makedirs(outdir, exist_ok=True)
    log = {"builder": None, "template": args.template or args.master,
           "slides": [], "warnings": []}

    # CJK font availability pre-flight: substitute only when a configured
    # font is missing and another Chinese font exists on this system.
    meta = spec.setdefault("deck_meta", {})
    ea0 = meta.get("font_ea", "Noto Sans CJK SC")
    ea, fams = _detect_cjk_font(ea0)
    if ea != ea0:
        meta["font_ea"] = ea
        log["warnings"].append({"issue": "cjk_font_substituted",
                                "detail": "%r not installed; using %r" % (ea0, ea)})
    elif fams is not None and not fams:
        log["warnings"].append({"issue": "no_cjk_font_found",
                                "detail": "fc-list reports no zh fonts; rendering may fall back"})

    # pre-flight layout budget on body area
    for i, sl in enumerate(spec.get("slides", []), 1):
        layout = sl.get("layout", "bullets")
        if layout in ("title", "closing", "section"):
            b = {"font_pt": sl.get("title_size", 28), "action": "ok"}
        elif layout == "two-col":
            b = LB.budget_slide(sl, 5.7, 5.1)
        elif layout == "figure":
            b = {"font_pt": sl.get("body_size", 22), "action": "ok"}
        elif layout == "bullets+figure":
            b = LB.budget_slide(sl, 7.4, 5.1)
        else:
            b = LB.budget_slide(sl, 11.5, 5.1)
        sl.setdefault("body_size", b["font_pt"])
        if b.get("action") == "shrunk":
            sl["body_size"] = b["font_pt"]
        if b.get("action") == "trim" and sl.get("bullets"):
            sl["body_size"] = max(b["font_pt"], LB.MIN_FLOOR)
            log["warnings"].append({"slide": i, "issue": "content_exceeds_page",
                                    "detail": "even %dpt overflows; trim content" % b["font_pt"]})
        tb = LB.budget_title(sl, 12.0, sl.get("title_size", 28))
        if not tb["fits"]:
            sl["title_size"] = 24
            log["warnings"].append({"slide": i, "issue": "title_too_long",
                                    "detail": "%d lines at 28pt; title reduced to 24pt" % tb["lines"]})
        nb = LB.check_notes(sl, " ".join(
            (x.get("text", "") if isinstance(x, dict) else str(x)) for x in sl.get("bullets", []) or []))
        log["slides"].append({"no": i, "layout": layout, "body_font_pt": sl.get("body_size"),
                              "title_font_pt": sl.get("title_size"), "notes": nb,
                              "budget": {k: b[k] for k in ("font_pt", "action") if k in b}})

    template = (args.template or args.master)
    if template and not os.path.exists(template):
        log["warnings"].append({"issue": "template_not_found", "detail": template})
        template = None

    if HAVE_PPTX:
        log["builder"] = "python-pptx"
        build_with_pythonpptx(spec, args.out, template, log)
    else:
        log["builder"] = "pptx_minimal(fallback, stdlib-only)"
        build_fallback(spec, args.out)
        for e in log.get("slides", []):
            e["inheritance"] = "standalone_minimal_fallback"
        if template:
            log["warnings"].append({"issue": "template_requires_pythonpptx",
                                    "detail": "python-pptx unavailable; built standalone deck"})
        if any(s.get("chart") for s in spec.get("slides", [])):
            log["warnings"].append({"issue": "chart_requires_pythonpptx",
                                    "detail": "charts skipped in stdlib fallback; quote the source table instead"})

    log_path = args.log or (os.path.splitext(args.out)[0] + ".layout_log.json")
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=1)
    print("pptx:", args.out)
    print("log :", log_path)
    print("builder:", log["builder"], "| warnings:", len(log["warnings"]))
    for w in log["warnings"]:
        print("  warn:", json.dumps(w, ensure_ascii=False))


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(json.dumps({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}))
        sys.exit(3)
