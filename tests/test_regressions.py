import hashlib
import json, os, subprocess, sys, tempfile, unittest
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from PIL import Image

ROOT=Path(__file__).resolve().parents[1]
SCRIPTS=ROOT/"scripts"

def run(script, *args):
    return subprocess.run([sys.executable, str(SCRIPTS/script)] + list(args),
                          capture_output=True, text=True)

def make_deck(path, notes=""):
    prs=Presentation()
    sl=prs.slides.add_slide(prs.slide_layouts[6])
    box=sl.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(3))
    box.text_frame.text="first line"
    p=box.text_frame.add_paragraph(); p.text="second line 38.2"
    r=p.add_run(); r.text=" tail"
    r.font.size=Pt(24); r.font.color.rgb=RGBColor(0xC0,0,0); r.font.bold=True
    if notes:
        sl.notes_slide.notes_text_frame.text=notes
    prs.save(path)

class RegressionTests(unittest.TestCase):
 def test_empty_evidence_fails(self):
  with tempfile.TemporaryDirectory() as d:
   paper=Path(d)/"p.txt"; em=Path(d)/"e.jsonl"; out=Path(d)/"out.json"
   paper.write_text("source text",encoding="utf-8"); em.write_text("",encoding="utf-8")
   r=run("evidence_check.py","--paper",str(paper),"--map",str(em),"--out",str(out))
   self.assertNotEqual(r.returncode,0); self.assertEqual(json.loads(out.read_text())["summary"]["verdict"],"fail")

 def test_missing_notes_and_evidence_fail_verifier(self):
  with tempfile.TemporaryDirectory() as d:
   ppt=Path(d)/"a.pptx"; plan=Path(d)/"plan.json"; out=Path(d)/"v.json"
   prs=Presentation(); sl=prs.slides.add_slide(prs.slide_layouts[6]); sl.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1)).text="Title"; prs.save(ppt)
   plan.write_text(json.dumps({"slides":[{"no":1,"title":"Title","layout":"title"}]}),encoding="utf-8")
   r=run("pptx_verify.py",str(ppt),str(plan),"--out",str(out))
   self.assertNotEqual(r.returncode,0); report=json.loads(out.read_text()); self.assertEqual(report["summary"]["verdict"],"fail")

 def test_render_clears_stale_preview(self):
  with tempfile.TemporaryDirectory() as d:
   out=Path(d)/"out"; out.mkdir(); (out/"fake.pdf").write_bytes(b"old"); (out/"fake-1.png").write_bytes(b"old")
   bad=Path(d)/"fake.pptx"; bad.write_bytes(b"not a pptx")
   r=run("render_preview.py",str(bad),"--outdir",str(out))
   self.assertNotEqual(r.returncode,0)
   self.assertFalse((out/"fake.pdf").exists()); self.assertFalse((out/"fake-1.png").exists())

 def test_template_content_slides_not_duplicated(self):
  with tempfile.TemporaryDirectory() as d:
   template=Path(d)/"template.pptx"; out=Path(d)/"out.pptx"; prs=Presentation(); sl=prs.slides.add_slide(prs.slide_layouts[6]); sl.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1)).text="SAMPLE"; prs.save(template)
   plan={"slides":[{"no":1,"layout":"title","title":"Generated","subtitle":"test","bullets":[],"notes":"notes"}]}
   spec=Path(d)/"plan.json"; spec.write_text(json.dumps(plan),encoding="utf-8")
   r=run("pptx_build.py",str(spec),str(out),str(template))
   self.assertEqual(r.returncode,0,r.stderr)
   built=Presentation(out); self.assertEqual(len(built.slides),1)
   self.assertNotIn("SAMPLE"," ".join(sh.text for sh in built.slides[0].shapes if sh.has_text_frame))

 def test_structural_locator_passes(self):
  # regression: structural evidence rows (no quote) must pass with normal locators
  with tempfile.TemporaryDirectory() as d:
   paper=Path(d)/"p.txt"; em=Path(d)/"e.jsonl"; out=Path(d)/"out.json"
   paper.write_text("some paper text",encoding="utf-8")
   em.write_text("\n".join(json.dumps({"slide_no":1,"type":"figure","locator":"Fig.1 p.3","quote":None}) for _ in range(1)),encoding="utf-8")
   r=run("evidence_check.py","--paper",str(paper),"--map",str(em),"--expected-slides","1","--out",str(out))
   self.assertEqual(r.returncode,0,json.loads(out.read_text()))
   em.write_text(json.dumps({"slide_no":1,"type":"table","locator":"Table 2","quote":None})+"\n",encoding="utf-8")
   r=run("evidence_check.py","--paper",str(paper),"--map",str(em),"--expected-slides","1","--out",str(out))
   self.assertEqual(r.returncode,0,json.loads(out.read_text()))

 def test_set_notes_works(self):
  # regression: set-notes previously crashed with NameError (missing layout_budget import)
  with tempfile.TemporaryDirectory() as d:
   ppt=Path(d)/"a.pptx"; make_deck(ppt)
   notes="承上：本页给出主结果。强调：数字来自原文逐字引用。预判：为何不用另一基线？下页说明。"
   r=run("pptx_edit.py",str(ppt),"set-notes","--slide","1","--text",notes)
   self.assertEqual(r.returncode,0,r.stderr)
   self.assertEqual(Presentation(ppt).slides[0].notes_slide.notes_text_frame.text,notes)
   # duplicated-body notes must be rejected
   r=run("pptx_edit.py",str(ppt),"set-notes","--slide","1","--text","first line second line 38.2 tail 完全相同正文")
   self.assertNotEqual(r.returncode,0)

 def test_replace_text_preserves_formatting(self):
  with tempfile.TemporaryDirectory() as d:
   ppt=Path(d)/"a.pptx"; make_deck(ppt)
   r=run("pptx_edit.py",str(ppt),"replace-text","--slide","1","--find","38.2","--text","41.7")
   self.assertEqual(r.returncode,0,r.stderr)
   sl=Presentation(ppt).slides[0]
   txt=" ".join(sh.text_frame.text for sh in sl.shapes if sh.has_text_frame)
   self.assertIn("41.7",txt); self.assertNotIn("38.2",txt)
   tail=[r2 for sh in sl.shapes if sh.has_text_frame for p in sh.text_frame.paragraphs for r2 in p.runs if r2.text==" tail"]
   self.assertTrue(tail)
   self.assertEqual(tail[0].font.size,Pt(24))
   self.assertEqual(tail[0].font.color.rgb,RGBColor(0xC0,0,0))
   self.assertTrue(tail[0].font.bold)

 def test_replace_text_repl_contains_find_terminates(self):
  # regression: replacement containing the needle must not loop forever
  with tempfile.TemporaryDirectory() as d:
   ppt=Path(d)/"a.pptx"; make_deck(ppt)
   r=run("pptx_edit.py",str(ppt),"replace-text","--slide","1","--find","38.2","--text","38.2（基线）")
   self.assertEqual(r.returncode,0,r.stderr)
   txt=" ".join(sh.text_frame.text for sh in Presentation(ppt).slides[0].shapes if sh.has_text_frame)
   self.assertIn("38.2（基线）",txt)
   self.assertNotIn("（基线）（基线）",txt)

 def test_add_slide_writes_notes(self):
  with tempfile.TemporaryDirectory() as d:
   ppt=Path(d)/"a.pptx"; make_deck(ppt)
   spec=Path(d)/"spec.json"
   spec.write_text(json.dumps({"title":"新增页","bullets":["要点一","要点二"],"notes":"承上：回应限制。强调：这是计划而非结果。预判：完成时间？给轮次。"}),encoding="utf-8")
   r=run("pptx_edit.py",str(ppt),"add-slide","--after","1","--spec",str(spec))
   self.assertEqual(r.returncode,0,r.stderr)
   prs=Presentation(ppt); self.assertEqual(len(prs.slides),2)
   self.assertTrue(prs.slides[1].has_notes_slide)
   self.assertTrue(prs.slides[1].notes_slide.notes_text_frame.text.startswith("承上"))

 def test_diff_captures_figure_change(self):
  with tempfile.TemporaryDirectory() as d:
   img=Path(d)/"f.png"; Image.new("RGB",(80,60),(255,0,0)).save(img)
   v1=Path(d)/"v1.json"; v2=Path(d)/"v2.json"; out=Path(d)/"diff.json"
   v1.write_text(json.dumps({"slides":[{"no":1,"title":"t","figure":{"images":[{"name":"Picture 2","left":8.3,"top":1.4,"width":4.3,"height":4.6}]},"bullets":[],"notes":"x"}]}),encoding="utf-8")
   v2.write_text(json.dumps({"slides":[{"no":1,"title":"t","figure":{"images":[{"name":"Picture 2","left":8.3,"top":1.4,"width":4.3,"height":4.1}]},"bullets":[],"notes":"x"}]}),encoding="utf-8")
   r=run("pptx_verify.py","diff",str(v1),str(v2),"--out",str(out))
   self.assertEqual(r.returncode,0,r.stderr)
   rep=json.loads(out.read_text())
   self.assertEqual(rep["ops"],1); self.assertEqual(rep["details"][0]["field"],"figure")

 # ---- v3 regressions -------------------------------------------------

 def test_extract_writes_paper_text_on_fitz_path(self):
  # regression: the PyMuPDF main path used to keep the text in memory only,
  # so paper_text.txt was missing and evidence_check could never pass
  import fitz
  with tempfile.TemporaryDirectory() as d:
   pdf=Path(d)/"p.pdf"; doc=fitz.open(); page=doc.new_page()
   page.insert_text((60,80),"Results reach 41.7% exact match.",fontsize=11)
   doc.save(str(pdf)); doc.close()
   out=Path(d)/"ex"
   r=run("extract_pdf.py",str(pdf),"--outdir",str(out))
   self.assertEqual(r.returncode,0,r.stderr)
   txt=out/"paper_text.txt"
   self.assertTrue(txt.exists(),"paper_text.txt must be written by the fitz path")
   self.assertIn("41.7%",txt.read_text(encoding="utf-8"))
   self.assertIn("===== PAGE 1 =====",txt.read_text(encoding="utf-8"))

 def test_template_43_has_no_duplicate_parts_and_no_overflow(self):
  # regression: only un-linking sldId left orphan parts -> duplicate slide1.xml
  # entries; and 16:9 hardcoded coordinates overflowed a 4:3 template
  import zipfile, collections
  with tempfile.TemporaryDirectory() as d:
   tpl=Path(d)/"t43.pptx"; prs=Presentation(); prs.slide_width=Inches(10); prs.slide_height=Inches(7.5)
   s=prs.slides.add_slide(prs.slide_layouts[1]); s.shapes.title.text="SAMPLE"; prs.save(str(tpl))
   img=Path(d)/"f.png"; Image.new("RGB",(400,300),(10,60,120)).save(img)
   plan={"deck_meta":{"slide_cap":5},"slides":[
     {"no":1,"layout":"bullets","title":"问题","bullets":["要点一","要点二"],
      "figure":{"path":str(img),"caption":"c"},"notes":"承上：上一页说清问题所在。强调：这里的证据来自 §3 原文，数值未被取整。预判：如果被问到为什么不用另一基线，就指向结果页的对照表。","role":"problem"},
     {"no":2,"layout":"bullets","title":"结论","bullets":["要点"],
      "notes":"承上：把问题、方法、结果、限制压缩成一页收尾。强调：结论强度与证据一致，不额外加强语气。预判：下一步做什么，就回答跨语言验证与门控正则化。","role":"conclusion"}]}
   spec=Path(d)/"plan.json"; spec.write_text(json.dumps(plan,ensure_ascii=False),encoding="utf-8")
   out=Path(d)/"o.pptx"
   r=run("pptx_build.py",str(spec),str(out),str(tpl))
   self.assertEqual(r.returncode,0,r.stderr)
   names=zipfile.ZipFile(str(out)).namelist()
   dups=[k for k,v in collections.Counter(names).items() if v>1]
   self.assertEqual(dups,[],"package must not contain duplicate parts")
   v=run("pptx_verify.py",str(out),str(spec),"--out",str(Path(d)/"v.json"))
   self.assertEqual(v.returncode,0,v.stdout+v.stderr)
   rep=json.loads((Path(d)/"v.json").read_text(encoding="utf-8"))
   self.assertEqual(rep["summary"]["fail"],0)

 def test_set_title_keeps_run_formatting(self):
  with tempfile.TemporaryDirectory() as d:
   ppt=Path(d)/"a.pptx"; prs=Presentation(); sl=prs.slides.add_slide(prs.slide_layouts[6])
   tb=sl.shapes.add_textbox(Inches(1),Inches(.5),Inches(8),Inches(1)); r0=tb.text_frame.paragraphs[0].add_run()
   r0.text="old title"; r0.font.size=Pt(30); r0.font.bold=True
   prs.save(str(ppt))
   r=run("pptx_edit.py",str(ppt),"set-title","--slide","1","--text","新标题")
   self.assertEqual(r.returncode,0,r.stderr)
   sl=Presentation(str(ppt)).slides[0]
   tgt=[s for s in sl.shapes if s.has_text_frame and s.text_frame.text.strip()][0]
   run0=tgt.text_frame.paragraphs[0].runs[0]
   self.assertEqual(run0.text,"新标题")
   self.assertEqual(run0.font.size,Pt(30))
   self.assertTrue(run0.font.bold)

 def test_figure_with_bullets_goes_to_right_column(self):
  # a figure page that keeps body text must not paint the picture over the text
  with tempfile.TemporaryDirectory() as d:
   img=Path(d)/"f.png"; Image.new("RGB",(400,300),(10,60,120)).save(img)
   plan={"slides":[{"no":1,"layout":"figure","title":"方法","bullets":["要点一","要点二"],
     "figure":{"path":str(img),"caption":"c"},"notes":"承上：上一页说清问题所在。强调：这里的证据来自 §3 原文，数值未被取整。预判：如果被问到为什么不用另一基线，就指向结果页的对照表。","role":"problem"}]}
   spec=Path(d)/"p.json"; spec.write_text(json.dumps(plan,ensure_ascii=False),encoding="utf-8")
   out=Path(d)/"o.pptx"; r=run("pptx_build.py",str(spec),str(out)); self.assertEqual(r.returncode,0,r.stderr)
   sl=Presentation(str(out)).slides[0]
   pic=[s for s in sl.shapes if s.shape_type==13][0]
   txt=[s for s in sl.shapes if s.has_text_frame and s.text_frame.text.startswith("要点一")][0]
   self.assertGreaterEqual(pic.left, txt.left+txt.width,"picture must not overlap the body text")

 def test_slide_cap_exceeded_fails(self):
  with tempfile.TemporaryDirectory() as d:
   plan={"deck_meta":{"slide_cap":1},"slides":[
     {"no":1,"title":"a","layout":"bullets","notes":"承上：上一页说清问题所在。强调：这里的证据来自 §3 原文，数值未被取整。预判：如果被问到为什么不用另一基线，就指向结果页的对照表。","role":"problem"},
     {"no":2,"title":"b","layout":"bullets","notes":"承上：上一页说清问题所在。强调：这里的证据来自 §3 原文，数值未被取整。预判：如果被问到为什么不用另一基线，就指向结果页的对照表。","role":"problem"}]}
   spec=Path(d)/"p.json"; spec.write_text(json.dumps(plan),encoding="utf-8")
   out=Path(d)/"o.pptx"; run("pptx_build.py",str(spec),str(out))
   v=run("pptx_verify.py",str(out),str(spec),"--out",str(Path(d)/"v.json"))
   self.assertNotEqual(v.returncode,0)
   rep=json.loads((Path(d)/"v.json").read_text(encoding="utf-8"))
   self.assertEqual(rep["slide_cap"]["ok"],False)

 def test_invented_number_fails_binding(self):
  with tempfile.TemporaryDirectory() as d:
   paper=Path(d)/"p.txt"; paper.write_text("ours reaches 41.7% versus 38.2% baseline",encoding="utf-8")
   em=Path(d)/"e.jsonl"; em.write_text(json.dumps({"slide_no":1,"type":"quote","locator":"p.1","quote":"ours reaches 41.7% versus 38.2% baseline"})+"\n",encoding="utf-8")
   deck=Path(d)/"deck.json"; deck.write_text(json.dumps({"slides":[{"no":1,"title":"结果","bullets":["精确匹配 41.7%","虚构 52.3%"]}]},ensure_ascii=False),encoding="utf-8")
   out=Path(d)/"o.json"
   r=run("evidence_check.py","--paper",str(paper),"--map",str(em),"--expected-slides","1","--deck",str(deck),"--out",str(out))
   self.assertNotEqual(r.returncode,0)
   rep=json.loads(out.read_text(encoding="utf-8"))
   self.assertEqual(rep["number_binding"]["invented"],1)

 def test_fallback_render_produces_matching_page_count(self):
  with tempfile.TemporaryDirectory() as d:
   plan={"slides":[{"no":1,"layout":"bullets","title":"标题","bullets":["要点"],
     "notes":"承上：上一页说清问题所在。强调：这里的证据来自 §3 原文，数值未被取整。预判：如果被问到为什么不用另一基线，就指向结果页的对照表。","role":"problem"}]}
   spec=Path(d)/"p.json"; spec.write_text(json.dumps(plan,ensure_ascii=False),encoding="utf-8")
   out=Path(d)/"o.pptx"; run("pptx_build.py",str(spec),str(out))
   r=run("render_preview.py",str(out),"--outdir",str(Path(d)/"prev"),"--no-layout-fallback")
   # without an office suite the strict mode reports failure honestly
   self.assertNotEqual(r.returncode,0)
   r2=run("render_preview.py",str(out),"--outdir",str(Path(d)/"prev2"))
   self.assertEqual(r2.returncode,0,r2.stdout+r2.stderr)
   rep=json.loads(r2.stdout)
   self.assertEqual(rep["status"],"layout_preview")
   self.assertFalse(rep["is_office_render"])
   self.assertTrue(rep["page_counts_match"])

 def test_chart_is_built_as_native_chart(self):
  with tempfile.TemporaryDirectory() as d:
   plan={"slides":[{"no":1,"layout":"chart","title":"结果","chart":{
       "type":"column","categories":["base","ours"],"series":[{"name":"EM","values":[38.2,41.7]}],
       "source":"Table 1"},"notes":"承上：过渡。强调：数据来自表 1。预判：误差范围是多少。"}]}
   spec=Path(d)/"p.json"; spec.write_text(json.dumps(plan,ensure_ascii=False),encoding="utf-8")
   out=Path(d)/"o.pptx"; r=run("pptx_build.py",str(spec),str(out)); self.assertEqual(r.returncode,0,r.stderr)
   sl=Presentation(str(out)).slides[0]
   charts=[s for s in sl.shapes if getattr(s,"has_chart",False) and s.has_chart]
   self.assertEqual(len(charts),1)
   vals=list(charts[0].chart.series[0].values)
   self.assertEqual(vals,[38.2,41.7])


 def test_snapshot_then_rollback_restores_bytes(self):
  # A JSONL row is not a recovery path; rollback must restore real bytes.
  with tempfile.TemporaryDirectory() as d:
   ppt=Path(d)/"d.pptx"; log=Path(d)/"versions.jsonl"; make_deck(str(ppt))
   r=run("pptx_edit.py",str(ppt),"snapshot","--label","build","--versions",str(log))
   self.assertEqual(r.returncode,0,r.stderr)
   base=hashlib.sha256(ppt.read_bytes()).hexdigest()
   r=run("pptx_edit.py",str(ppt),"set-title","--slide","1","--text","changed",
         "--versions",str(log)); self.assertEqual(r.returncode,0,r.stderr)
   self.assertNotEqual(hashlib.sha256(ppt.read_bytes()).hexdigest(),base)
   r=run("pptx_edit.py",str(ppt),"rollback","--to","v0001","--versions",str(log))
   self.assertEqual(r.returncode,0,r.stderr)
   self.assertEqual(hashlib.sha256(ppt.read_bytes()).hexdigest(),base)
   # the restored state is recorded as a new version, history is not rewritten
   rows=[json.loads(l) for l in log.read_text(encoding="utf-8").splitlines() if l.strip()]
   self.assertEqual([x["version"] for x in rows],["v0001","v0002","v0003"])
   self.assertEqual(rows[-1]["op"],"rollback")
   self.assertTrue((Path(d)/"versions"/"v0002_settitle.pptx").is_file())

 def test_rollback_to_unknown_version_is_refused(self):
  with tempfile.TemporaryDirectory() as d:
   ppt=Path(d)/"d.pptx"; log=Path(d)/"versions.jsonl"; make_deck(str(ppt))
   run("pptx_edit.py",str(ppt),"snapshot","--label","build","--versions",str(log))
   before=hashlib.sha256(ppt.read_bytes()).hexdigest()
   r=run("pptx_edit.py",str(ppt),"rollback","--to","v9999","--versions",str(log))
   self.assertNotEqual(r.returncode,0)
   self.assertEqual(hashlib.sha256(ppt.read_bytes()).hexdigest(),before)

 def test_result_init_copies_contract_fields_verbatim(self):
  with tempfile.TemporaryDirectory() as d:
   case=Path(d)/"case.json"; out=Path(d)/"result.json"
   case.write_text(json.dumps({"case_id":"c-1","output_contract":{
       "deck_file":"x","evidence":"y","summary":"z","extra_field":"w"}}),encoding="utf-8")
   r=run("result_init.py","--case",str(case),"--out",str(out))
   self.assertEqual(r.returncode,0,r.stderr)
   res=json.loads(out.read_text(encoding="utf-8"))
   for k in ("deck_file","evidence","summary","extra_field"): self.assertIn(k,res)
   self.assertEqual(res["case_id"],"c-1"); self.assertEqual(res["status"],"in_progress")
   r=run("result_validate.py","--case",str(case),"--result",str(out))
   self.assertEqual(r.returncode,0,r.stdout)

 def test_result_init_refuses_to_clobber_finished_result(self):
  with tempfile.TemporaryDirectory() as d:
   case=Path(d)/"case.json"; out=Path(d)/"result.json"
   case.write_text(json.dumps({"case_id":"c-1","output_contract":{"summary":"z"}}),encoding="utf-8")
   out.write_text(json.dumps({"case_id":"c-1","status":"complete","summary":"done"}),encoding="utf-8")
   r=run("result_init.py","--case",str(case),"--out",str(out))
   self.assertEqual(r.returncode,2)
   self.assertEqual(json.loads(out.read_text(encoding="utf-8"))["summary"],"done")
   r=run("result_init.py","--case",str(case),"--out",str(out),"--force")
   self.assertEqual(r.returncode,0)

 def test_run_case_states_partial_when_cap_exceeded(self):
  # Honesty gate: a red gate must not be reported as "complete".
  with tempfile.TemporaryDirectory() as d:
   case=Path(d)/"case.json"; paper=Path(d)/"paper.txt"; plan=Path(d)/"plan.json"
   case.write_text(json.dumps({"case_id":"c-1","output_contract":{"summary":"s"}}),encoding="utf-8")
   paper.write_text("原文 38.2 与 41.7。\n",encoding="utf-8")
   n="承上：承接上一页。强调：本页只陈述原文已有结论。预判：听众会追问适用边界。"
   plan.write_text(json.dumps({"deck_meta":{"summary":"t"},"slides":[
     {"no":1,"layout":"bullets","role":"problem","title":"问题","bullets":["要点一"],"notes":n},
     {"no":2,"layout":"bullets","role":"conclusion","title":"结论","bullets":["要点二"],"notes":n}]},
     ensure_ascii=False),encoding="utf-8")
   out=Path(d)/"out"
   r=run("run_case.py","--case",str(case),"--paper",str(paper),"--plan",str(plan),
         "--outdir",str(out),"--slide-cap","1")
   self.assertEqual(r.returncode,1)
   res=json.loads((out/"result.json").read_text(encoding="utf-8"))
   self.assertEqual(res["status"],"partial")
   self.assertTrue(res["limitations"])
   self.assertTrue((out/"versions"/"v0001_snapshot_build.pptx").is_file())
   r=run("result_validate.py","--case",str(case),"--result",str(out/"result.json"))
   self.assertEqual(r.returncode,0,r.stdout)


if __name__=="__main__": unittest.main()
