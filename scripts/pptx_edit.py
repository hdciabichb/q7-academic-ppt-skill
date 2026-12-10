#!/usr/bin/env python3
"""Auditable, targeted edits for PowerPoint files.

Guarantees:
- Edits are confined to the requested slide; master and other slides are untouched.
- replace-text / set-bullets preserve existing run and paragraph formatting
  (source-preserving edits; no whole-text-frame rewrites).
- Every successful edit appends one versions.jsonl row (ts/op/slide/summary/
  before-after SHA-256); failed edits write no history row.
"""
import argparse, hashlib, json, os, sys, time, shutil, tempfile
from copy import deepcopy
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import layout_budget as LB  # noqa: E402


def sha256(p):
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for b in iter(lambda: f.read(65536), b""):
            h.update(b)
    return h.hexdigest()


def find_text_shape(slide, needle):
    return next((s for s in slide.shapes
                 if getattr(s, "has_text_frame", False) and needle in s.text_frame.text), None)


def atomic_save(prs, path):
    fd, tmp = tempfile.mkstemp(suffix=".pptx", dir=os.path.dirname(os.path.abspath(path)))
    os.close(fd)
    try:
        prs.save(tmp)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def versions_dir(path):
    return os.path.join(os.path.dirname(os.path.abspath(path)), "versions")


def read_versions(log):
    if not os.path.exists(log):
        return []
    rows = []
    with open(log, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line:
                try:
                    rows.append(json.loads(line))
                except ValueError:
                    continue
    return rows


def log_version(path, log, op, slide, summary, before, label=None):
    """Append one history row AND keep a full snapshot of the resulting file.

    A JSONL row alone is not a recovery path: rebuilding from a plan JSON cannot
    restore hand-edited or template-derived pages. Each successful version is
    therefore copied to versions/vNNNN_<op>.pptx so rollback is a real file copy.
    """
    rows = read_versions(log)
    vno = "v%04d" % (len(rows) + 1)
    vdir = versions_dir(path)
    os.makedirs(vdir, exist_ok=True)
    snap_name = "%s_%s%s.pptx" % (vno, op.replace("-", ""),
                                  ("_" + label.replace(" ", "_")) if label else "")
    snap_path = os.path.join(vdir, snap_name)
    shutil.copy2(path, snap_path)
    row = {"ts": time.strftime("%Y-%m-%dT%H:%M:%S%z"), "version": vno, "op": op,
           "slide": slide, "summary": summary, "label": label,
           "snapshot": os.path.join("versions", snap_name).replace("\\", "/"),
           "file_sha256_before": before, "file_sha256_after": sha256(path)}
    with open(log, "a", encoding="utf-8") as f:
        f.write(json.dumps(row, ensure_ascii=False) + "\n")
    return row


def commit(prs, path, log, op, slide, summary, before, label=None):
    """Save, then record history + snapshot in one step (no orphan history)."""
    atomic_save(prs, path)
    return log_version(path, log, op, slide, summary, before, label=label)


def do_rollback(path, log, target, reason=None):
    """Restore a previous version by copying its snapshot back over `path`.

    History is never rewritten: a rollback is appended as a new version whose
    snapshot is the restored file, so a reviewer can see both the abandoned and
    the restored state and roll forward again.
    """
    rows = read_versions(log)
    if not rows:
        raise SystemExit("no version history at %s" % log)
    target = (target or "last").strip()
    if target in ("last", "prev", "-1"):
        pick = rows[-1]
    else:
        pick = next((r for r in rows if r.get("version") == target), None)
        if pick is None and target.startswith("v"):
            pick = next((r for r in rows if r.get("version") == "v%04d" % int(target[1:])
                         ), None)
        if pick is None:  # accept a sha256 prefix
            pick = next((r for r in rows
                         if str(r.get("file_sha256_after", "")).startswith(target)), None)
        if pick is None:
            raise SystemExit("version %r not found; known: %s"
                             % (target, ", ".join(r.get("version", "?") for r in rows)))
    snap = pick.get("snapshot")
    if not snap:
        raise SystemExit("version %s has no snapshot" % pick.get("version"))
    snap_abs = snap if os.path.isabs(snap) else os.path.join(
        os.path.dirname(os.path.abspath(path)), snap)
    if not os.path.isfile(snap_abs):
        raise SystemExit("snapshot missing on disk: %s" % snap_abs)
    before = sha256(path) if os.path.isfile(path) else "-"
    tmp = path + ".rollback.tmp"
    shutil.copy2(snap_abs, tmp)
    os.replace(tmp, path)
    row = log_version(path, log, "rollback", None,
                      "restore %s (%s)" % (pick.get("version"), pick.get("summary", "")),
                      before, label="restored_" + str(pick.get("version")))
    return {"ok": True, "op": "rollback", "restored_version": pick.get("version"),
            "reason": reason, "sha256_before": before, "sha256_after": sha256(path),
            "new_version": row["version"], "versions_log": log}


def _replace_in_paragraph(para, find, repl):
    """Replace every occurrence of `find` inside one paragraph, run by run.

    Formatting is preserved: the replacement text inherits the rPr of the run
    where the match starts; untouched runs are never rewritten.
    Occurrences are scanned once (left to right, non-overlapping) and applied
    right to left, so a replacement string that itself contains `find` does not
    loop. Returns True if at least one replacement happened.
    """
    runs = list(para.runs)
    if not runs or not find:
        return False
    texts = [r.text for r in runs]
    full = "".join(texts)
    if find not in full:
        return False
    # collect non-overlapping occurrence offsets
    spans, idx = [], 0
    while True:
        hit = full.find(find, idx)
        if hit < 0:
            break
        spans.append(hit)
        idx = hit + len(find)
    changed = False
    for start in reversed(spans):
        end = start + len(find)
        cum, pos = [], 0
        for t in texts:
            cum.append(pos)
            pos += len(t)
        first_idx = last_idx = None
        for i, t in enumerate(texts):
            if len(t) > 0 and cum[i] <= start < cum[i] + len(t):
                first_idx = i
            if len(t) > 0 and cum[i] < end <= cum[i] + len(t):
                last_idx = i
        if first_idx is None or last_idx is None:
            continue
        if first_idx == last_idx:
            local_s = start - cum[first_idx]
            local_e = end - cum[first_idx]
            runs[first_idx].text = texts[first_idx][:local_s] + repl + texts[first_idx][local_e:]
        else:
            first_run, last_run = runs[first_idx], runs[last_idx]
            local_s = start - cum[first_idx]
            local_e = end - cum[last_idx]
            first_run.text = texts[first_idx][:local_s] + repl
            tail = texts[last_idx][local_e:]
            if tail:
                last_run.text = tail
            else:
                last_run._r.getparent().remove(last_run._r)
            for r in runs[first_idx + 1:last_idx]:
                r._r.getparent().remove(r._r)
        runs = [r for r in para.runs]
        texts = [r.text for r in runs]
        changed = True
    return changed


def replace_text(sl, find, text):
    done = False
    for s in sl.shapes:
        if not getattr(s, "has_text_frame", False):
            continue
        for para in s.text_frame.paragraphs:
            done = _replace_in_paragraph(para, find, text) or done
    if not done:
        # still present but spanning paragraphs: refuse instead of collapsing
        # the whole frame's formatting
        if any(find in s.text_frame.text for s in sl.shapes if s.has_text_frame):
            raise SystemExit("text spans multiple paragraphs; refused to preserve formatting")
        raise SystemExit("text not found")
    return "replace %r -> %r" % (find[:40], text[:40])


def set_notes(sl, text):
    body = " ".join(x.text for x in sl.shapes if x.has_text_frame)
    chk = LB.check_notes({"notes": text}, body)
    if not chk.get("ok"):
        raise SystemExit("notes rejected: " + str(chk.get("reason")))
    sl.notes_slide.notes_text_frame.text = text
    return "set notes (%d chars)" % len(text)


def set_bullets(sl, bullets, bullets_file):
    from pptx.oxml.ns import qn
    if bullets_file:
        data = json.load(open(bullets_file, encoding="utf-8"))
        bullets = data.get("bullets", []) if isinstance(data, dict) else data
    if not isinstance(bullets, list) or not bullets:
        raise SystemExit("bullets must be a non-empty list")
    body = next((s for s in sl.shapes
                 if s.has_text_frame and s.top > 914400 * 1.2 and s.width > 914400 * 4), None)
    if body is None:
        raise SystemExit("body shape not found")
    tf = body.text_frame
    old_paras = list(tf.paragraphs)
    # capture template formatting from the existing body (pPr + first rPr)
    tmpl_p = deepcopy(old_paras[0]._p) if old_paras else None
    rpr_src = None
    if old_paras and old_paras[0].runs:
        rpr_src = deepcopy(old_paras[0].runs[0]._r.find(qn("a:rPr")))
    if tmpl_p is not None:
        for r in tmpl_p.findall(qn("a:r")):
            tmpl_p.remove(r)
    tf.clear()
    for i, item in enumerate(bullets):
        text = item.get("text", "") if isinstance(item, dict) else str(item)
        if not text.strip():
            raise SystemExit("empty bullet")
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if tmpl_p is not None:
            p._p[:] = [deepcopy(ch) for ch in tmpl_p]
        lvl = int(item.get("level", 0)) if isinstance(item, dict) else 0
        ppr = p._p.find(qn("a:pPr"))
        if ppr is not None:
            ppr.set("lvl", str(lvl))
        r = p.add_run()
        r.text = text
        if rpr_src is not None:
            r._r.insert(0, deepcopy(rpr_src))
    return "set %d bullets" % len(bullets)


def set_figure(sl, image, caption, find, slide_size=None):
    from pptx.util import Inches
    from PIL import Image
    if not image or not os.path.isfile(image):
        raise SystemExit("valid --image required")
    with Image.open(image) as im:
        iw, ih = im.size
    SW, SH = slide_size or (13.333, 7.5)
    sx, sy = SW / 13.333, SH / 7.5
    # Replace only the picture matching an explicit --find alt/text if provided;
    # otherwise add, never delete unrelated pictures.
    if find:
        target = next((s for s in sl.shapes if s.shape_type == 13
                       and find.lower() in (getattr(s, "name", "") + " " +
                                            getattr(s, "alternative_text", "")).lower()), None)
        if target is None:
            raise SystemExit("target picture not found; no shapes removed")
        left, top, width, height = target.left, target.top, target.width, target.height
        target._element.getparent().remove(target._element)
    else:
        left, top = Inches(8.35 * sx), Inches(1.45 * sy)
        width, height = Inches(4.35 * sx), Inches(4.6 * sy)
    scale = min(width / (iw / 96.0), height / (ih / 96.0))
    pic = sl.shapes.add_picture(image, left, top,
                                int(iw / 96.0 * scale * 914400), int(ih / 96.0 * scale * 914400))
    if caption:
        tb = sl.shapes.add_textbox(left, int(top + height - Inches(.35)), width, Inches(.3))
        tb.text_frame.text = caption
    return "insert/replace figure with caption"


def add_slide(prs, spec, after):
    """Insert a page using the deck's own layout placeholders when available,
    so theme fonts/colours and the 4:3-or-16:9 geometry are inherited instead
    of being overridden by hardcoded 16:9 coordinates."""
    from pptx.util import Inches, Pt
    from pptx.oxml.ns import qn

    def pick_layout():
        want = ("title and content", "标题和内容", "content")
        for lay in prs.slide_layouts:
            if any(w in lay.name.lower() for w in want):
                return lay
        return prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]

    def ph_type(ph):
        pe = ph._element.find(qn("p:nvSpPr") + "/" + qn("p:nvPr") + "/" + qn("p:ph"))
        return (pe.get("type") if pe is not None else None) or "body"

    SW = prs.slide_width / 914400.0
    SH = prs.slide_height / 914400.0
    sx, sy = SW / 13.333, SH / 7.5

    new = prs.slides.add_slide(pick_layout())
    title = spec.get("title", "")
    body = spec.get("bullets", [])
    title_ph = body_ph = None
    for ph in new.placeholders:
        t = ph_type(ph)
        if t in ("title", "ctrTitle") and title_ph is None:
            title_ph = ph
        elif t in ("body", "objText", "subTitle") and body_ph is None:
            body_ph = ph

    if title_ph is not None:
        title_ph.text_frame.text = title
    else:
        box = new.shapes.add_textbox(Inches(.8 * sx), Inches(.5 * sy),
                                     Inches(11.7 * sx), Inches(.8 * sy))
        box.text_frame.text = title
        if box.text_frame.paragraphs[0].runs:
            box.text_frame.paragraphs[0].runs[0].font.size = Pt(24)
            box.text_frame.paragraphs[0].runs[0].font.bold = True
    texts = [b.get("text", "") if isinstance(b, dict) else str(b) for b in body]
    if body_ph is not None:
        tf = body_ph.text_frame
        tf.clear()
        for i, t in enumerate(texts):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.add_run().text = t
    else:
        bodybox = new.shapes.add_textbox(Inches(1 * sx), Inches(1.6 * sy),
                                         Inches(11 * sx), Inches(5.2 * sy))
        bodybox.text_frame.clear()
        for i, t in enumerate(texts):
            para = bodybox.text_frame.paragraphs[0] if i == 0 else bodybox.text_frame.add_paragraph()
            para.text = t
            for run in para.runs:
                run.font.size = Pt(18)
    if spec.get("notes"):
        new.notes_slide.notes_text_frame.text = spec["notes"]
    # Move newly created slide to requested position by reordering sldId.
    n = len(prs.slides) - 1
    if after is None:
        after = n
    if after < 0 or after > n:
        raise SystemExit("--after must be between 0 and current slide count")
    ids = prs.slides._sldIdLst
    new_id = ids[-1]
    ids.remove(new_id)
    ids.insert(after, new_id)
    return after + 1


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("op", choices=["replace-text", "set-title", "set-bullets", "set-notes",
                                   "set-figure", "delete-shape", "add-slide",
                                   "snapshot", "rollback", "versions"])
    ap.add_argument("--slide", type=int)
    ap.add_argument("--after", type=int)
    ap.add_argument("--find")
    ap.add_argument("--text")
    ap.add_argument("--text-file")
    ap.add_argument("--bullets-file")
    ap.add_argument("--image")
    ap.add_argument("--caption")
    ap.add_argument("--spec")
    ap.add_argument("--versions")
    ap.add_argument("--to")
    ap.add_argument("--label")
    ap.add_argument("--reason")
    a = ap.parse_args()

    if not os.path.isfile(a.pptx):
        raise SystemExit("PPTX not found")
    log = a.versions or os.path.splitext(a.pptx)[0] + ".versions.jsonl"

    if a.op == "versions":
        rows = read_versions(log)
        print(json.dumps({"ok": True, "versions_log": log, "count": len(rows),
                          "versions": [{k: r.get(k) for k in
                                        ("version", "ts", "op", "slide", "summary",
                                         "label", "snapshot", "file_sha256_after")}
                                       for r in rows]}, ensure_ascii=False, indent=1))
        return

    if a.op == "rollback":
        print(json.dumps(do_rollback(a.pptx, log, a.to, a.reason), ensure_ascii=False))
        return

    if a.op == "snapshot":
        # Register the current file as a version (e.g. right after a build).
        row = log_version(a.pptx, log, "snapshot", None,
                          a.label or "initial", sha256(a.pptx), label=a.label or "init")
        print(json.dumps({"ok": True, "op": "snapshot", "version": row["version"],
                          "snapshot": row["snapshot"], "versions_log": log},
                         ensure_ascii=False))
        return

    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    prs = Presentation(a.pptx)
    before = sha256(a.pptx)
    n = len(prs.slides)

    if a.op == "add-slide":
        if not a.spec:
            raise SystemExit("--spec required")
        spec = json.load(open(a.spec, encoding="utf-8"))
        new_no = add_slide(prs, spec, a.after)
        summary = "add slide -> no.%d" % new_no
        row = commit(prs, a.pptx, log, a.op, new_no, summary, before)
        print(json.dumps({"ok": True, "op": a.op, "slide": new_no, "version": row["version"],
                          "sha256_before": before, "sha256_after": sha256(a.pptx),
                          "versions_log": log}, ensure_ascii=False))
        return

    if not a.slide or a.slide < 1 or a.slide > n:
        raise SystemExit("slide index out of range")
    sl = prs.slides[a.slide - 1]

    if a.op == "replace-text":
        if not a.find or a.text is None:
            raise SystemExit("--find and --text required")
        summary = replace_text(sl, a.find, a.text)
    elif a.op == "set-title":
        if a.text is None:
            raise SystemExit("--text required")
        shapes = [s for s in sl.shapes if s.has_text_frame and s.text_frame.text.strip()]
        if not shapes:
            raise SystemExit("no title/text shape")
        shape = next((s for s in shapes
                      if getattr(s, "is_placeholder", False) and s.placeholder_format.type == 1),
                     None) or min(shapes, key=lambda s: s.top)
        # Keep the original run formatting (theme font, size, colour, weight):
        # rewrite the first run in place and drop the surplus runs/paragraphs
        # instead of assigning .text, which resets every run to defaults.
        tf = shape.text_frame
        paras = list(tf.paragraphs)
        p0 = paras[0]
        runs = list(p0.runs)
        if runs:
            runs[0].text = a.text
            for r in runs[1:]:
                r._r.getparent().remove(r._r)
        else:
            p0.add_run().text = a.text
        for p in paras[1:]:
            p._p.getparent().remove(p._p)
        summary = "set title"
    elif a.op == "set-bullets":
        summary = set_bullets(sl, None, a.bullets_file)
    elif a.op == "set-notes":
        text = a.text if a.text is not None else (
            Path(a.text_file).read_text(encoding="utf-8") if a.text_file else "")
        summary = set_notes(sl, text)
    elif a.op == "set-figure":
        summary = set_figure(sl, a.image, a.caption, a.find,
                             (prs.slide_width / 914400.0, prs.slide_height / 914400.0))
    elif a.op == "delete-shape":
        if not a.find:
            raise SystemExit("--find required")
        sh = find_text_shape(sl, a.find)
        if sh is None:
            raise SystemExit("shape not found")
        sh._element.getparent().remove(sh._element)
        summary = "delete matching text shape"
    else:  # pragma: no cover
        raise SystemExit("unknown op")

    row = commit(prs, a.pptx, log, a.op, a.slide, summary, before)
    print(json.dumps({"ok": True, "op": a.op, "slide": a.slide, "version": row["version"],
                      "sha256_before": before, "sha256_after": sha256(a.pptx),
                      "versions_log": log}, ensure_ascii=False))


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(json.dumps({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}))
        raise SystemExit(3)
