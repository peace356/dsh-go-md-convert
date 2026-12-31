#!/usr/bin/env python3
"""Markdown -> DOCX / PDF converter with Chinese typography."""
import os, re, sys, glob

# ---------------- Markdown parsing ----------------
def parse_md(text):
    blocks = []
    lines = text.split("\n")
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if not s:
            i += 1
            continue
        if s.startswith("```"):
            i += 1
            code = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code.append(lines[i])
                i += 1
            i += 1
            blocks.append(("code", "\n".join(code)))
            continue
        m = re.match(r"^(#{1,6})\s+(.*)$", s)
        if m:
            blocks.append(("h%d" % len(m.group(1)), m.group(2).strip()))
            i += 1
            continue
        if re.match(r"^---+$", s):
            blocks.append(("hr", None))
            i += 1
            continue
        if s.startswith(">"):
            buf = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                buf.append(re.sub(r"^>\s?", "", lines[i].strip()))
                i += 1
            blocks.append(("quote", "\n".join(buf)))
            continue
        if s.startswith("|"):
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(lines[i].strip())
                i += 1
            blocks.append(("table", rows))
            continue
        if re.match(r"^[-*]\s+", s) or re.match(r"^\d+\.\s+", s):
            items = []
            while i < len(lines) and (
                re.match(r"^[-*]\s+", lines[i].strip())
                or re.match(r"^\d+\.\s+", lines[i].strip())
            ):
                items.append(lines[i].strip())
                i += 1
            blocks.append(("list", items))
            continue
        buf = [s]
        i += 1
        while i < len(lines):
            t = lines[i].strip()
            if (
                not t
                or t.startswith(("#", ">", "|", "```"))
                or re.match(r"^[-*]\s+", t)
                or re.match(r"^\d+\.\s+", t)
                or re.match(r"^---+$", t)
            ):
                break
            buf.append(t)
            i += 1
        blocks.append(("p", "\n".join(buf)))
    return blocks


def split_bold(text):
    """yield (segment, is_bold)"""
    parts = re.split(r"(\*\*.+?\*\*)", text)
    for p in parts:
        if not p:
            continue
        if p.startswith("**") and p.endswith("**") and len(p) > 4:
            yield (p[2:-2], True)
        else:
            yield (p, False)


def split_table_row(row):
    row = row.strip()
    if row.startswith("|"):
        row = row[1:]
    if row.endswith("|"):
        row = row[:-1]
    return [c.strip() for c in row.split("|")]


# ---------------- DOCX ----------------
def build_docx(md_path, out_path):
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    def set_run(run, size=10.5, bold=False, east="宋体", ascii_font="Times New Roman",
                color=None):
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = ascii_font
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.append(rFonts)
        rFonts.set(qn("w:ascii"), ascii_font)
        rFonts.set(qn("w:hAnsi"), ascii_font)
        rFonts.set(qn("w:eastAsia"), east)
        if color is not None:
            run.font.color.rgb = color

    def set_cell_bg(cell, hexcolor):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), hexcolor)
        tcPr.append(shd)

    def add_runs(par, text, size, bold=False, east="宋体", color=None):
        for seg, b in split_bold(text):
            r = par.add_run(seg)
            set_run(r, size=size, bold=bold or b, east=east, color=color)

    doc = Document()
    sec = doc.sections[0]
    sec.page_height = Cm(29.7)
    sec.page_width = Cm(21.0)
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2.2)
    sec.left_margin = Cm(2.4)
    sec.right_margin = Cm(2.4)

    # page number footer
    footer_p = sec.footer.paragraphs[0]
    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = footer_p.add_run("第 ")
    set_run(fr, size=9, east="宋体", color=RGBColor(0x66, 0x66, 0x66))
    run = footer_p.add_run()
    fld1 = OxmlElement("w:fldChar"); fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = " PAGE "
    fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end")
    run._r.append(fld1); run._r.append(instr); run._r.append(fld2)
    set_run(run, size=9, east="宋体", color=RGBColor(0x66, 0x66, 0x66))
    fr2 = footer_p.add_run(" 页")
    set_run(fr2, size=9, east="宋体", color=RGBColor(0x66, 0x66, 0x66))

    heading_sizes = {1: 20, 2: 15, 3: 12.5, 4: 11.5, 5: 11, 6: 10.5}
    blocks = parse_md(open(md_path, encoding="utf-8").read())
    first_h1 = True
    for kind, payload in blocks:
        if kind == "h1":
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            add_runs(p, payload, heading_sizes[1], bold=True, east="黑体",
                     color=RGBColor(0x1F, 0x3A, 0x5F))
            p.paragraph_format.space_before = Pt(6 if first_h1 else 18)
            p.paragraph_format.space_after = Pt(14 if first_h1 else 10)
            first_h1 = False
        elif kind in ("h2", "h3", "h4", "h5", "h6"):
            lvl = int(kind[1])
            p = doc.add_paragraph()
            add_runs(p, payload, heading_sizes[lvl], bold=True, east="黑体",
                     color=RGBColor(0x1F, 0x3A, 0x5F))
            p.paragraph_format.space_before = Pt(14 if lvl <= 3 else 10)
            p.paragraph_format.space_after = Pt(6)
        elif kind == "p":
            p = doc.add_paragraph()
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.line_spacing = 1.35
            p.paragraph_format.space_after = Pt(7)
            lines = payload.split("\n")
            for idx, line in enumerate(lines):
                add_runs(p, line, 10.5)
                if idx < len(lines) - 1:
                    p.add_run().add_break()
        elif kind == "quote":
            for line in payload.split("\n"):
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Cm(0.8)
                p.paragraph_format.line_spacing = 1.3
                p.paragraph_format.space_after = Pt(2)
                add_runs(p, line, 10.5, color=RGBColor(0x44, 0x44, 0x44))
        elif kind == "list":
            for it in payload:
                m = re.match(r"^(\d+)\.\s+(.*)$", it)
                if m:
                    text = "%s. %s" % (m.group(1), m.group(2))
                    bullet = True
                else:
                    text = re.sub(r"^[-*]\s+", "", it)
                    bullet = True
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Cm(0.75)
                p.paragraph_format.first_line_indent = Cm(-0.5)
                p.paragraph_format.line_spacing = 1.3
                p.paragraph_format.space_after = Pt(3)
                r = p.add_run("• " if bullet else "")
                set_run(r, 10.5)
                add_runs(p, text, 10.5)
        elif kind == "table":
            rows = [split_table_row(r) for r in payload]
            rows = [r for r in rows if not all(re.match(r"^:?-{2,}:?$", c) for c in r)]
            if not rows:
                continue
            ncol = max(len(r) for r in rows)
            rows = [r + [""] * (ncol - len(r)) for r in rows]
            table = doc.add_table(rows=len(rows), cols=ncol)
            table.style = "Table Grid"
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            for ri, row in enumerate(rows):
                for ci, cell in enumerate(row):
                    c = table.cell(ri, ci)
                    c.text = ""
                    par = c.paragraphs[0]
                    par.paragraph_format.space_after = Pt(1)
                    par.paragraph_format.space_before = Pt(1)
                    add_runs(par, cell, 9, bold=(ri == 0),
                             color=RGBColor(0x1F, 0x3A, 0x5F) if ri == 0 else None)
                    if ri == 0:
                        set_cell_bg(c, "EDF1F7")
            doc.add_paragraph().paragraph_format.space_after = Pt(4)
        elif kind == "hr":
            p = doc.add_paragraph()
            pPr = p._p.get_or_add_pPr()
            pBdr = OxmlElement("w:pBdr")
            bottom = OxmlElement("w:bottom")
            bottom.set(qn("w:val"), "single"); bottom.set(qn("w:sz"), "6")
            bottom.set(qn("w:space"), "1"); bottom.set(qn("w:color"), "CCCCCC")
            pBdr.append(bottom); pPr.append(pBdr)
        elif kind == "code":
            for line in payload.split("\n"):
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Cm(0.5)
                p.paragraph_format.space_after = Pt(0)
                r = p.add_run(line if line else " ")
                set_run(r, 9.5, east="宋体", ascii_font="Consolas")

    doc.save(out_path)
    return out_path


# ---------------- PDF ----------------
def find_cjk_ttc():
    cands = []
    cands += glob.glob("/usr/share/fonts/**/wqy*.ttc", recursive=True)
    cands += glob.glob("/usr/share/fonts/**/*[Ww]enQuanYi*", recursive=True)
    cands += glob.glob("/usr/share/fonts/**/DroidSansFallback*.ttf", recursive=True)
    return cands[0] if cands else None


def build_pdf(md_path, out_path):
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import cm
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Table,
                                    TableStyle, HRFlowable, KeepTogether)
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.pdfmetrics import registerFontFamily

    font_name = None
    ttc = find_cjk_ttc()
    if ttc:
        try:
            from reportlab.pdfbase.ttfonts import TTFont
            pdfmetrics.registerFont(TTFont("CJK", ttc, subfontIndex=0))
            font_name = "CJK"
            try:
                registerFontFamily("CJK", normal="CJK", bold="CJK", italic="CJK", boldItalic="CJK")
            except Exception:
                pass
        except Exception:
            font_name = None
    if not font_name:
        from reportlab.pdfbase.cidfonts import UnicodeCIDFont
        pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
        font_name = "STSong-Light"

    SYMBOL_MAP = {"\u2705": "\u221a", "\u274c": "\u00d7", "\u2714": "\u221a", "\u2718": "\u00d7"}

    def esc(t):
        for k, v in SYMBOL_MAP.items():
            t = t.replace(k, v)
        return (t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))

    def inline(t):
        out = []
        for seg, bold in split_bold(t):
            s = esc(seg)
            s = re.sub(r"`([^`]+)`", r"\1", s)
            out.append("<b>%s</b>" % s if bold else s)
        return "".join(out).replace("\n", "<br/>")

    body = ParagraphStyle("body", fontName=font_name, fontSize=10.5, leading=17,
                          alignment=4, wordWrap="CJK", spaceAfter=6,
                          textColor=colors.HexColor("#222222"))
    hstyles = {
        1: ParagraphStyle("h1", fontName=font_name, fontSize=19, leading=26, alignment=1,
                          textColor=colors.HexColor("#1F3A5F"), spaceAfter=14, spaceBefore=6),
        2: ParagraphStyle("h2", fontName=font_name, fontSize=14, leading=21,
                          textColor=colors.HexColor("#1F3A5F"), spaceBefore=14, spaceAfter=6),
        3: ParagraphStyle("h3", fontName=font_name, fontSize=12, leading=18,
                          textColor=colors.HexColor("#1F3A5F"), spaceBefore=10, spaceAfter=5),
        4: ParagraphStyle("h4", fontName=font_name, fontSize=11, leading=17,
                          textColor=colors.HexColor("#1F3A5F"), spaceBefore=8, spaceAfter=4),
    }
    quote_style = ParagraphStyle("quote", parent=body, fontSize=10.3, leading=16.5,
                                 leftIndent=14, textColor=colors.HexColor("#4A4A4A"),
                                 spaceAfter=3)
    code_style = ParagraphStyle("code", parent=body, fontSize=9, leading=14,
                                leftIndent=10, textColor=colors.HexColor("#333333"),
                                spaceAfter=0)
    bullet_style = ParagraphStyle("bullet", parent=body, leftIndent=16, bulletIndent=4,
                                  spaceAfter=3, bulletFontName=font_name,
                                  bulletFontSize=10.5, bulletColor=colors.HexColor("#1F3A5F"))

    avail_w = A4[0] - 4.8 * cm
    story = []
    blocks = parse_md(open(md_path, encoding="utf-8").read())
    for kind, payload in blocks:
        if kind in ("h1", "h2", "h3", "h4"):
            lvl = int(kind[1])
            story.append(Paragraph(inline(payload), hstyles[lvl]))
        elif kind in ("h5", "h6"):
            story.append(Paragraph("<b>%s</b>" % inline(payload), hstyles[4]))
        elif kind == "p":
            story.append(Paragraph(inline(payload), body))
        elif kind == "quote":
            for line in payload.split("\n"):
                story.append(Paragraph(inline(line), quote_style))
            story.append(Spacer(1, 3))
        elif kind == "list":
            for it in payload:
                m = re.match(r"^(\d+)\.\s+(.*)$", it)
                if m:
                    txt = "<b>%s.</b> %s" % (m.group(1), inline(m.group(2)))
                else:
                    txt = inline(re.sub(r"^[-*]\s+", "", it))
                story.append(Paragraph(txt, bullet_style, bulletText="•"))
        elif kind == "table":
            rows = [split_table_row(r) for r in payload]
            rows = [r for r in rows if not all(re.match(r"^:?-{2,}:?$", c) for c in r)]
            if not rows:
                continue
            ncol = max(len(r) for r in rows)
            rows = [r + [""] * (ncol - len(r)) for r in rows]
            tstyle = ParagraphStyle("tc", fontName=font_name, fontSize=8.6, leading=12.6,
                                    wordWrap="CJK", textColor=colors.HexColor("#222222"))
            thead = ParagraphStyle("th", parent=tstyle, textColor=colors.HexColor("#1F3A5F"))
            maxlens = [max(len(r[c]) for r in rows) or 1 for c in range(ncol)]
            total = sum(maxlens)
            colw = [max(avail_w * l / total, avail_w / (ncol * 2.2)) for l in maxlens]
            scale = avail_w / sum(colw)
            colw = [w * scale for w in colw]
            data = []
            for ri, row in enumerate(rows):
                data.append([Paragraph(inline(c), thead if ri == 0 else tstyle) for c in row])
            t = Table(data, colWidths=colw, repeatRows=1)
            t.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#EDF1F7")),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#B8C4D6")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ]))
            story.append(t)
            story.append(Spacer(1, 8))
        elif kind == "hr":
            story.append(Spacer(1, 5))
            story.append(HRFlowable(width="100%", thickness=0.6,
                                    color=colors.HexColor("#CCCCCC")))
            story.append(Spacer(1, 5))
        elif kind == "code":
            for line in payload.split("\n"):
                story.append(Paragraph(esc(line) if line else " ", code_style))

    title = os.path.splitext(os.path.basename(md_path))[0]

    def on_page(canvas, docobj):
        canvas.saveState()
        canvas.setFont(font_name, 8.5)
        canvas.setFillColor(colors.HexColor("#666666"))
        canvas.drawCentredString(A4[0] / 2, 1.15 * cm, "— %d —" % docobj.page)
        canvas.setFont(font_name, 7.5)
        canvas.drawString(2.4 * cm, 1.15 * cm, title)
        canvas.restoreState()

    doc = SimpleDocTemplate(out_path, pagesize=A4,
                            leftMargin=2.4 * cm, rightMargin=2.4 * cm,
                            topMargin=2.2 * cm, bottomMargin=2.2 * cm,
                            title=title, author="md-convert")
    doc.build(story, onFirstPage=on_page, onLaterPages=on_page)
    return out_path


if __name__ == "__main__":
    argv = sys.argv[1:]
    flags = {a for a in argv if a.startswith("--")}
    files = [a for a in argv if not a.startswith("--")]
    want_pdf = "--docx-only" not in flags
    want_docx = "--pdf-only" not in flags
    if not files:
        print("usage: convert_docs.py [--pdf-only|--docx-only] file.md ...", file=sys.stderr)
        sys.exit(2)
    for f in files:
        base = os.path.splitext(f)[0]
        if want_docx:
            print("DOCX:", build_docx(f, base + ".docx"))
        if want_pdf:
            print("PDF :", build_pdf(f, base + ".pdf"))
