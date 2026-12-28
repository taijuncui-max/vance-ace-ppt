#!/usr/bin/env python3
"""整份 pptx 全局字体替换（默认 PingFang SC / 苹方-简），latin+ea+cs 三处都写。
用法: python3 unify_font.py "输入.pptx" ["输出.pptx"] [字体名]
"""
import sys
from pptx import Presentation
from pptx.oxml.ns import qn


def _runs(shape):
    if shape.has_text_frame:
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                yield r
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                for p in cell.text_frame.paragraphs:
                    for r in p.runs:
                        yield r
    if shape.shape_type == 6:
        for sp in shape.shapes:
            for r in _runs(sp):
                yield r


def main():
    src = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 and sys.argv[2].endswith(".pptx") else src
    font = sys.argv[-1] if sys.argv[-1] not in (src, out) else "PingFang SC"
    prs = Presentation(src)
    n = 0
    for sl in prs.slides:
        for sh in sl.shapes:
            for r in _runs(sh):
                r.font.name = font
                rPr = r.font._rPr
                for tag in ("a:ea", "a:cs"):
                    e = rPr.find(qn(tag))
                    if e is None:
                        e = rPr.makeelement(qn(tag), {})
                        rPr.append(e)
                    e.set("typeface", font)
                n += 1
    prs.save(out)
    print("unified %d runs -> %s (%s)" % (n, out, font))


if __name__ == "__main__":
    main()