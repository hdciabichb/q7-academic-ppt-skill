#!/usr/bin/env python3
"""Create a reproducible, editable-structure snapshot of an existing PPTX."""
import argparse, json, os, hashlib
from pptx import Presentation

def main():
 ap=argparse.ArgumentParser(); ap.add_argument("pptx"); ap.add_argument("--out",default=None); a=ap.parse_args()
 prs=Presentation(a.pptx); slides=[]
 for i,sl in enumerate(prs.slides,1):
  texts=[]; images=[]
  for sh in sl.shapes:
   if sh.has_text_frame:
    t=sh.text_frame.text.strip()
    if t: texts.append(t)
   if sh.shape_type==13:
    images.append({"name":sh.name,"left":round(sh.left/914400,3),"top":round(sh.top/914400,3),"width":round(sh.width/914400,3),"height":round(sh.height/914400,3)})
  notes=sl.notes_slide.notes_text_frame.text.strip() if sl.has_notes_slide else ""
  slides.append({"no":i,"title":texts[0] if texts else "","layout":sl.slide_layout.name,"role":"existing",
                 "bullets":texts[1:],"figure":{"images":images} if images else None,"notes":notes})
 result={"source":os.path.abspath(a.pptx),"sha256":hashlib.sha256(open(a.pptx,"rb").read()).hexdigest(),
         "slide_width_in":round(prs.slide_width/914400,3),"slide_height_in":round(prs.slide_height/914400,3),"slides":slides}
 out=a.out or os.path.splitext(a.pptx)[0]+".snapshot.json"
 with open(out,"w",encoding="utf-8") as f: json.dump(result,f,ensure_ascii=False,indent=2)
 print(json.dumps({"ok":True,"slides":len(slides),"sha256":result["sha256"],"out":out},ensure_ascii=False))
if __name__=="__main__":
 try: main()
 except Exception as e: print(json.dumps({"ok":False,"error":str(e)})); raise SystemExit(3)
