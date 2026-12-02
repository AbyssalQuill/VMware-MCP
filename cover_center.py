"""封面字段绝对居中（制表位法，纯文本段落，不用表格）。
用法: python cover_center.py <报告.docx> "学期=2026-2027（1）" "课程名称=Linux操作系统" ...
原理: 每行 = 标签 + TAB(左制表位) + 下划线TAB(居中制表位) + 值 + 下划线TAB(右制表位)；
      去掉模板里的 firstLineChars（它会盖掉 firstLine）；整块宽度 360pt 居中于版心。
坑:  Word 居中对齐不计行尾空格，所以不能靠补空格对齐。
"""
import sys, docx
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT as T

TEXTW, LAB, UL = 415.3, 120, 240          # 版心宽(A4 左右各3.175cm)、标签区、下划线区
I = (TEXTW - LAB - UL) / 2; P = I + LAB; C = P + UL / 2; R = P + UL
path, items = sys.argv[1], [a.split("=", 1) for a in sys.argv[2:]]
d = docx.Document(path); used = []
for key, val in items:
    para = next(p for p in d.paragraphs if p not in used and
                p.text.replace("\t", "").replace(" ", "").replace("\u3000", "").startswith(key))
    used.append(para)
    lab = para.text.split("：")[0].strip() + "："
    for r in list(para.runs): r._r.getparent().remove(r._r)
    pPr = para._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is not None:
        for a in ("firstLineChars", "leftChars", "hangingChars"): ind.attrib.pop(qn("w:" + a), None)
    pf = para.paragraph_format; pf.first_line_indent = Pt(0); pf.left_indent = Pt(I)
    t = pPr.find(qn("w:tabs"))
    if t is not None: pPr.remove(t)
    pf.tab_stops.add_tab_stop(Pt(P), T.LEFT); pf.tab_stops.add_tab_stop(Pt(C), T.CENTER); pf.tab_stops.add_tab_stop(Pt(R), T.RIGHT)
    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    para.add_run(lab + "\t").font.size = Pt(16)
    r = para.add_run("\t" + val + "\t"); r.font.size = Pt(16); r.underline = True
d.save(path); print("ok", len(items))
