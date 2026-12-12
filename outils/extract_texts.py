#!/usr/bin/env python3
"""Extrait les paragraphes à réécrire, dans l'ordre exact du parcours du générateur."""
import json, os, sys
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

_DEFAULT_SRC = "/mnt/vibefs/uploads/4d845356-4609-43ab-8819-d8f7e0e48ab5/zm5wI1y3-150722 livret broderie sans bords def.pptx"
SRC = sys.argv[1] if len(sys.argv) > 1 else os.environ.get("PPTX_SRC", _DEFAULT_SRC)
THRESHOLD = 100

prs = Presentation(SRC)

def walk_texts(shapes, out):
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            walk_texts(sh.shapes, out)
        elif getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
            for para in sh.text_frame.paragraphs:
                t = "".join(r.text for r in para.runs)
                if t.strip():
                    out.append(t)

pages = {}
for i, slide in enumerate(prs.slides, 1):
    out = []
    walk_texts(slide.shapes, out)
    sel = [t for t in out if len(t) > THRESHOLD]
    if sel:
        pages[str(i)] = sel

_here = os.path.dirname(os.path.abspath(__file__))
json.dump(pages, open(os.path.join(_here, "to_rewrite.json"), "w"), ensure_ascii=False)
print("pages:", len(pages), "| paragraphes:", sum(len(v) for v in pages.values()),
      "| chars:", sum(len(t) for v in pages.values() for t in v))
for n in [str(k) for k in range(4, 25)]:
    if n in pages:
        print(n, "->", len(pages[n]), ["%d:%s" % (i, t[:38]) for i, t in enumerate(pages[n])])
