"""Small Markdown-to-PDF renderer for Lenty reports (reportlab). Handles the subset the report uses:
# / ## / ### headings, paragraphs, **bold**, *italic line*, - bullets, 1. numbered items, | tables |,
![alt](image.png), ``` fenced code ``` blocks, and <!-- pagebreak -->. Chinese uses WenQuanYi Zen Hei when available; Indonesian uses the English fonts."""
import os, re
from pathlib import Path
from xml.sax.saxutils import escape
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (Image, KeepTogether, PageBreak, Paragraph, Preformatted, SimpleDocTemplate, Spacer,
                                Table, TableStyle)

FONTS = {
    "en": [("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")],
    "zh": [(f, f) for f in [os.environ.get("LENTY_CJK_FONT", ""),
                            "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
                            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
                            "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
                            "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
                            "/Library/Fonts/Arial Unicode.ttf",
                            "C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/simhei.ttf"] if f],
}
FONTS["id"] = FONTS["en"]   # Indonesian: Latin script, same fonts as English


CJK_RUN = re.compile(r"[\u3000-\u303f\u4e00-\u9fff\uff00-\uffef]+")


def cjk_font_available():
    return any(os.path.exists(reg) for reg, _ in FONTS["zh"])

def _fonts(lang):
    for reg, bold in FONTS.get(lang, []):
        if os.path.exists(reg):
            kw = {"subfontIndex": 0} if reg.endswith(".ttc") else {}
            pdfmetrics.registerFont(TTFont(f"R-{lang}", reg, **kw))
            pdfmetrics.registerFont(TTFont(f"B-{lang}", bold, **kw))
            from reportlab.lib.fonts import addMapping
            addMapping(f"R-{lang}", 0, 0, f"R-{lang}"); addMapping(f"R-{lang}", 1, 0, f"B-{lang}")
            addMapping(f"R-{lang}", 0, 1, f"R-{lang}"); addMapping(f"R-{lang}", 1, 1, f"B-{lang}")
            return f"R-{lang}", f"B-{lang}"
    return "Helvetica", "Helvetica-Bold"

def render(md_path, pdf_path, lang="en", title="Report", footer="Lenty AI"):
    md_path, pdf_path = Path(md_path), Path(pdf_path)
    R, B = _fonts(lang)
    BLUE = colors.HexColor("#2a6f97")
    wrap = "CJK" if lang == "zh" else None
    def ps(name, **kw):
        base = dict(fontName=R, fontSize=9.2, leading=13.2)
        base.update(kw)
        if wrap:
            base["wordWrap"] = wrap
        return ParagraphStyle(name, **base)
    st = {
        "h1": ps("h1", fontName=B, fontSize=20, leading=25, spaceAfter=10, textColor=BLUE),
        "h2": ps("h2", fontName=B, fontSize=13, leading=17, spaceBefore=4, spaceAfter=6, textColor=BLUE),
        "h3": ps("h3", fontName=B, fontSize=10.2, leading=14, spaceBefore=6, spaceAfter=3),
        "p": ps("p", spaceAfter=6),
        "it": ps("it", fontSize=8.8, textColor=colors.HexColor("#555555"), spaceAfter=8),
        "li": ps("li", leftIndent=12, bulletIndent=2, spaceAfter=3),
        "td": ps("td", fontSize=7.8, leading=10),
        "th": ps("th", fontName=B, fontSize=7.8, leading=10),
        # code: Courier is built in and monospaced; Chinese reports use the CJK font so a lender's own column names show
        "code": ParagraphStyle("code", fontName=R if lang == "zh" else "Courier", fontSize=6.9, leading=8.6,
                               leftIndent=4, backColor=colors.HexColor("#f4f6f8"), borderPadding=4, spaceBefore=2, spaceAfter=10),
    }
    text = md_path.read_text()
    # an English or Indonesian report can still hold Chinese: a lender's own column names (section 2) or values. Those runs
    # are set in the CJK font where there is one, so they don't come out as blanks.
    cjk = _fonts("zh")[0] if lang != "zh" and CJK_RUN.search(text) and cjk_font_available() else None
    def inline(s):
        s = escape(s)
        s = re.sub(r"\*\*(.+?)\*\*", rf'<font name="{B}">\1</font>', s)
        if cjk:
            s = CJK_RUN.sub(lambda m: f'<font name="{cjk}">{m.group(0)}</font>', s)
        return s
    W = A4[0] - 3.4 * cm
    flow, lines, i = [], text.splitlines(), 0
    while i < len(lines):
        l = lines[i]
        if l.startswith("# "):
            flow.append(Spacer(1, 3 * cm)); flow.append(Paragraph(inline(l[2:]), st["h1"]))
        elif l.startswith("## "):
            flow.append(Paragraph(inline(l[3:]), st["h2"]))
        elif l.startswith("### "):
            flow.append(Paragraph(inline(l[4:]), st["h3"]))
        elif l.startswith("```"):
            code, i = [], i + 1
            while i < len(lines) and not lines[i].startswith("```"):
                code.append(lines[i]); i += 1
            cst = st["code"] if not (cjk and CJK_RUN.search("\n".join(code))) else ParagraphStyle("code_cjk", parent=st["code"], fontName=cjk)
            flow.append(Preformatted("\n".join(code), cst))
        elif l.strip() == "<!-- pagebreak -->":
            flow.append(PageBreak())
        elif l.startswith("|"):
            rows = []
            while i < len(lines) and lines[i].startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if not set("".join(cells)) <= set("-: "):
                    rows.append(cells)
                i += 1
            ncol = len(rows[0])
            def vis(x):
                x = re.sub(r"\*\*", "", x)
                return sum(2 if ord(ch) > 0x2e80 else 1 for ch in x)
            body = [max([vis(r[c]) for r in rows[1:] if c < len(r)] or [0]) for c in range(ncol)]
            head = [vis(rows[0][c]) for c in range(ncol)]
            lens = [max(7, min(max(bd, (hd + 1) // 2), 60)) for bd, hd in zip(body, head)]
            tot = sum(lens)
            widths = [W * x / tot for x in lens]
            if lang == "id":   # Indonesian headers are long single words ("Pinjaman", "Nominal"): don't split words or numbers
                def _need(c):
                    hw = [pdfmetrics.stringWidth(x, B, 7.8) for x in re.split(r"\s+", rows[0][c].replace("**", "")) if x]
                    bw = [pdfmetrics.stringWidth(x, B if "**" in r[c] else R, 7.8) for r in rows[1:] if c < len(r)
                          for x in re.split(r"\s+", r[c].replace("**", "")) if x]
                    return max(hw + bw + [0]) + 14   # + cell padding 6 + 6
                need = [_need(c) for c in range(ncol)]
                short = sum(max(n - w_, 0) for n, w_ in zip(need, widths))
                slack = [max(w_ - n, 0) for w_, n in zip(widths, need)]
                if short > 0 and sum(slack) >= short:
                    widths = [max(w_, n) - (short * sl / sum(slack)) for w_, n, sl in zip(widths, need, slack)]
                elif short > 0:     # too many columns to fit every word: share the width in proportion to need
                    widths = [W * n / sum(need) for n in need]
            data = [[Paragraph(inline(c), st["th" if r == 0 else "td"]) for c in row] + [""] * (ncol - len(row))
                    for r, row in enumerate(rows)]
            t = Table(data, colWidths=widths, repeatRows=1)
            t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#eef2f5")),
                                   ("LINEBELOW", (0, 0), (-1, 0), 0.6, BLUE),
                                   ("LINEBELOW", (0, 1), (-1, -1), 0.25, colors.HexColor("#d6d6d6")),
                                   ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                                   ("TOPPADDING", (0, 0), (-1, -1), 2.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5)]))
            flow.append(t); flow.append(Spacer(1, 8)); continue
        elif l.startswith("!["):
            f = l.rsplit("](", 1)[1].rstrip().rstrip(")")
            p = md_path.parent / f
            iw, ih = ImageReader(str(p)).getSize()
            w = W * (0.76 if lang == "id" else 0.82)   # Indonesian text runs longer; keeps each section on its page
            flow.append(KeepTogether([Image(str(p), width=w, height=w * ih / iw), Spacer(1, 6)]))
        elif l.startswith("- "):
            flow.append(Paragraph(inline(l[2:]), st["li"], bulletText="•"))
        elif re.match(r"^\d+\. ", l):
            n, txt = l.split(". ", 1)
            flow.append(Paragraph(inline(txt), st["li"], bulletText=n + "."))
        elif l.startswith("*") and l.endswith("*") and not l.startswith("**"):
            flow.append(Paragraph(inline(l.strip("*")), st["it"]))
        elif l.strip():
            flow.append(Paragraph(inline(l), st["p"]))
        i += 1

    def on_page(c, doc):
        if doc.page == 1:
            return
        c.saveState(); c.setFont(R, 7.5); c.setFillColor(colors.HexColor("#777777"))
        c.drawString(1.7 * cm, 1.0 * cm, footer)
        c.drawRightString(A4[0] - 1.7 * cm, 1.0 * cm, str(doc.page))
        c.restoreState()
    doc = SimpleDocTemplate(str(pdf_path), pagesize=A4, leftMargin=1.7 * cm, rightMargin=1.7 * cm,
                            topMargin=1.5 * cm, bottomMargin=1.6 * cm, title=title, author="Lenty AI")
    doc.build(flow, onFirstPage=on_page, onLaterPages=on_page)
    return pdf_path
