"""Black-and-white minimalist answer sheet (答题纸) builder for the VMware MCP.

Spec (dict / JSON):
{
  "title": "主观题答题纸",
  "subtitle": "数据采集与预处理技术　　2026年11月30日",          # optional
  "info": [["姓名", "张三"], ["学号", "2025xxxx"], ["班级", "25数据2"]],   # optional, one centered line
  "blocks": [
    {"type": "section",  "text": "二、填空题"},
    {"type": "line",     "num": "1", "text": "答案"},            # 题号 + 一行答案
    {"type": "question", "num": "1", "text": "题目简称"},        # 小标题，num/text 都可省
    {"type": "hint",     "text": "一句话思路"},
    {"type": "label",    "text": "代码  a.py"},                 # 粗体小标签（命令/代码/运行结果）
    {"type": "code",     "lines": ["..."]},                      # 或 "file": "a.py"；size 默认 9，行数>12 允许跨页
    {"type": "image",    "path": "shot.png", "caption": "运行结果", "width_cm": 15.4, "trim": true},
    {"type": "item",     "prefix": "(1)　", "text": "一条步骤", "keep": false},
    {"type": "text",     "text": "正文段落，首行缩进两字"},
    {"type": "pagebreak"}
  ],
  "out_docx": "x.docx", "out_doc": "x.doc"                      # out_doc 需要本机 Word
}

Design (what the user approved): A4, 宋体小四 1.5 倍行距, 黑体标题, no colours, no shading, no header, no table
borders except the code box; footer "第N页　共M页"; figures get a thin grey frame and "图N　说明" caption;
code lines starting with # are grey; CJK/Latin auto spacing is switched off so "25数据2" stays tight.
Terminal screenshots (dark bg 1E1E1E) are trimmed to their content height (trim=true) before insertion.
"""
import os

BLACK = (0, 0, 0)
GRAY = (0x40, 0x40, 0x40)


def build(spec, base_dir="."):
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_BREAK
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement, parse_xml

    TEXT_W = 16.0
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.top_margin, sec.bottom_margin = Cm(2.3), Cm(2.2)
    sec.left_margin, sec.right_margin = Cm(2.5), Cm(2.5)
    sec.footer_distance = Cm(1.1)
    fig = {"n": 0}

    st = doc.styles["Normal"]
    st.font.size = Pt(12)
    st.font.name = "Times New Roman"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    st.paragraph_format.space_before = st.paragraph_format.space_after = Pt(0)
    st.paragraph_format.line_spacing = 1.5
    ppr = st.element.get_or_add_pPr()
    for t in ("w:autoSpaceDE", "w:autoSpaceDN"):
        e = OxmlElement(t); e.set(qn("w:val"), "0"); ppr.append(e)

    def fonts(r, ascii_, east):
        rpr = r._element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts"); rpr.insert(0, rf)
        for k in ("w:ascii", "w:hAnsi", "w:cs"):
            rf.set(qn(k), ascii_)
        rf.set(qn("w:eastAsia"), east)

    def run(p, text, size=None, bold=None, color=None, east="宋体", ascii_="Times New Roman"):
        r = p.add_run(text)
        fonts(r, ascii_, east)
        if size: r.font.size = Pt(size)
        if bold is not None: r.bold = bold
        if color is not None: r.font.color.rgb = RGBColor(*color)
        return r

    def para(align=None, before=0, after=0, line=1.5, keep_next=False, indent_first=None, left=None, hanging=None):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before, pf.space_after = Pt(before), Pt(after)
        pf.line_spacing = line
        pf.keep_with_next = keep_next
        if align is not None: p.alignment = align
        if indent_first is not None: pf.first_line_indent = Pt(indent_first)
        if left is not None: pf.left_indent = Cm(left)
        if hanging is not None: pf.first_line_indent = Cm(-hanging)
        return p

    def trim(path):
        from PIL import Image, ImageChops
        im = Image.open(path).convert("RGB")
        bg = Image.new("RGB", im.size, (30, 30, 30))
        box = ImageChops.difference(im, bg).convert("L").point(lambda v: 255 if v > 12 else 0).getbbox()
        if not box:
            return path
        # a row height ≈ H / 26 for the default terminal; keep one spare row at the bottom
        row = max(1, round(im.size[1] / 26))
        h = min(im.size[1], ((box[3] + row - 1) // row) * row + row // 2)
        out_dir = os.path.join(base_dir, "_trim"); os.makedirs(out_dir, exist_ok=True)
        out = os.path.join(out_dir, os.path.basename(path))
        im.crop((0, 0, im.size[0], h)).save(out)
        return out

    def code_block(lines, size=9, split_ok=None):
        if split_ok is None:
            split_ok = len(lines) > 12
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tblPr = tbl._tbl.tblPr
        b = OxmlElement("w:tblBorders")
        for s in ("top", "left", "bottom", "right"):
            e = OxmlElement(f"w:{s}")
            e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "4"); e.set(qn("w:space"), "0"); e.set(qn("w:color"), "808080")
            b.append(e)
        tblPr.append(b)
        m = OxmlElement("w:tblCellMar")
        for k, v in (("top", 90), ("left", 200), ("bottom", 90), ("right", 140)):
            e = OxmlElement(f"w:{k}"); e.set(qn("w:w"), str(v)); e.set(qn("w:type"), "dxa"); m.append(e)
        tblPr.append(m)
        tbl.autofit = False
        lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
        for gc in tbl._tbl.tblGrid.findall(qn("w:gridCol")):
            gc.set(qn("w:w"), str(int(TEXT_W / 2.54 * 1440)))
        cell = tbl.rows[0].cells[0]
        cell.width = Cm(TEXT_W)
        if not split_ok:
            tbl.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for i, ln in enumerate(lines):
            p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
            pf = p.paragraph_format
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.line_spacing = Pt(14.5)
            pf.space_before = pf.space_after = Pt(0)
            if ln == "":
                run(p, " ", size=size, ascii_="Consolas"); continue
            run(p, ln, size=size, ascii_="Consolas", east="宋体", color=GRAY if ln.lstrip().startswith("#") else BLACK)
        g = para(line=1.0, after=2)
        g.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        g.paragraph_format.line_spacing = Pt(5)

    def field(p, instr):
        r = run(p, "", size=9, color=GRAY)
        for kind in ("begin", "instr", "separate", "text", "end"):
            if kind == "instr":
                e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = instr
            elif kind == "text":
                e = OxmlElement("w:t"); e.text = "1"
            else:
                e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), kind)
            r._r.append(e)

    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(fp, "第", size=9, color=GRAY); field(fp, "PAGE"); run(fp, "页　共", size=9, color=GRAY)
    field(fp, "NUMPAGES"); run(fp, "页", size=9, color=GRAY)

    # ---- title block
    if spec.get("title"):
        p = para(align=WD_ALIGN_PARAGRAPH.CENTER, after=2, line=1.2)
        run(p, spec["title"], size=22, bold=True, east="黑体", ascii_="Arial")
    if spec.get("subtitle"):
        p = para(align=WD_ALIGN_PARAGRAPH.CENTER, after=10, line=1.2)
        run(p, spec["subtitle"], size=11, color=GRAY)
    if spec.get("info"):
        p = para(align=WD_ALIGN_PARAGRAPH.CENTER, before=2, after=6)
        for i, (k, v) in enumerate(spec["info"]):
            if i:
                run(p, "　　　")
            run(p, f"{k}：", size=12, bold=True)
            run(p, str(v), size=12)

    # ---- blocks
    for idx, b in enumerate(spec.get("blocks") or []):
        t = b.get("type")
        if t == "section":
            p = para(before=16, after=8, line=1.2, keep_next=True)
            run(p, b["text"], size=14, bold=True, east="黑体", ascii_="Arial")
        elif t == "question":
            p = para(before=12, after=4, line=1.3, keep_next=True)
            num, text = b.get("num", ""), b.get("text", "")
            if num: run(p, str(num), size=13, bold=True, east="黑体", ascii_="Arial")
            if text: run(p, (f"　{text}" if num else text), size=12, bold=True, east="黑体", ascii_="Arial")
        elif t == "line":
            p = para(line=1.6, after=3)
            run(p, f"{b['num']}．", size=12, bold=True); run(p, b["text"], size=12)
        elif t == "hint":
            p = para(line=1.4, after=2); run(p, b["text"], size=10.5, color=GRAY)
        elif t == "label":
            p = para(before=6, after=3, line=1.2, keep_next=True)
            run(p, b["text"], size=11, bold=True, east="黑体", ascii_="Arial")
        elif t == "text":
            p = para(indent_first=24); run(p, b["text"], size=12)
        elif t == "item":
            p = para(keep_next=bool(b.get("keep")))
            run(p, b.get("prefix", ""), size=12, bold=True); run(p, b.get("text", ""), size=12)
        elif t == "code":
            lines = b.get("lines")
            if lines is None:
                with open(os.path.join(base_dir, b["file"]), encoding="utf-8") as f:
                    lines = f.read().rstrip("\n").split("\n")
            code_block(lines, size=float(b.get("size", 9)), split_ok=b.get("split_ok"))
        elif t == "image":
            path = b["path"] if os.path.isabs(b["path"]) else os.path.join(base_dir, b["path"])
            if b.get("trim", True):
                path = trim(path)
            p = para(align=WD_ALIGN_PARAGRAPH.CENTER, before=2, after=2, line=1.0, keep_next=True)
            pic = p.add_run().add_picture(path, width=Cm(float(b.get("width_cm", 15.4))))
            pic._inline.graphic.graphicData.pic.spPr.append(parse_xml(
                '<a:ln xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="9525">'
                '<a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:ln>'))
            fig["n"] += 1
            if b.get("caption") is not None:
                c = para(align=WD_ALIGN_PARAGRAPH.CENTER, after=8, line=1.2)
                run(c, f"图{fig['n']}　{b['caption']}", size=9.5, color=GRAY)
        elif t == "pagebreak":
            p = doc.add_paragraph(); p.add_run().add_break(WD_BREAK.PAGE)
        else:
            raise ValueError("block %d: unknown type %r" % (idx, t))

    out = os.path.abspath(spec["out_docx"])
    os.makedirs(os.path.dirname(out), exist_ok=True)
    doc.save(out)
    return out
