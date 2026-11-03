"""PDF and PowerPoint copies of the cadence review.

Each file is one slide per page, in the same order as the web review. The logo
files are embedded unchanged: white on the dark title and closing slides, red
on the white slides.
"""
from pathlib import Path

_LOGO_DIR = (Path(__file__).resolve().parent.parent / "cdw-c-2023-logos-dl-all"
             / "cdw-c-2023-logos-dl-png")
WHITE_LOGO = _LOGO_DIR / "cdw-c-2023-white.png"
RED_LOGO = _LOGO_DIR / "cdw-c-2023-rgb.png"
RED = "#CC0000"
INK = "#2B2B2B"
MUTED = "#666666"
ZEBRA = "#F7F7F7"
PALE = "#FAF3F3"
TABLE_CAP = 12


def _logo(path):
    return path if path.is_file() else None


def _expand(slides):
    """Split a long table across slides so every row is in the file."""
    out = []
    for slide in slides:
        blocks = list(slide.get("blocks") or [])
        index = next((i for i, block in enumerate(blocks)
                      if block.get("type") == "table" and len(block.get("rows") or []) > TABLE_CAP),
                     None)
        if index is None:
            out.append(slide)
            continue
        table = blocks[index]
        before, after = blocks[:index], blocks[index + 1:]
        rows = table["rows"]
        bold = set(table.get("bold") or [])
        start, first, size = 0, True, 8 if before else TABLE_CAP
        while start < len(rows):
            chunk = rows[start:start + size]
            copied = dict(slide)
            copied["title"] = slide["title"] if first else slide["title"] + " (continued)"
            copied["blocks"] = (before if first else []) + [{
                "type": "table", "headers": table["headers"], "rows": chunk,
                "numeric": list(table.get("numeric") or []),
                "bold": [i for i in range(len(chunk)) if (start + i) in bold],
            }] + (after if start + size >= len(rows) else [])
            if not first:
                copied["subtitle"] = ""
            out.append(copied)
            start += size
            size = TABLE_CAP
            first = False
    return out


def write_pdf(path, slides, customer):
    from reportlab.lib.colors import HexColor, white
    from reportlab.lib.units import inch
    from reportlab.pdfgen import canvas

    slides = _expand(slides)
    page = (13.333 * inch, 7.5 * inch)
    width, height = page
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    pdf = canvas.Canvas(str(out), pagesize=page)
    pdf.setTitle(f"{customer} Azure TAM Cadence Review")
    red, ink = HexColor(RED), HexColor(INK)
    white_logo, red_logo = _logo(WHITE_LOGO), _logo(RED_LOGO)
    total = len(slides)

    def wrap(text, font, size, limit):
        lines, current = [], ""
        for word in str(text or "").split():
            trial = (current + " " + word).strip()
            if pdf.stringWidth(trial, font, size) <= limit:
                current = trial
            else:
                if current:
                    lines.append(current)
                current = word
        if current:
            lines.append(current)
        return lines or [""]

    def footer(number):
        pdf.setStrokeColor(HexColor("#E6E6E6"))
        pdf.setLineWidth(0.6)
        pdf.line(36, 28, width - 36, 28)
        pdf.setFillColor(HexColor("#888888"))
        pdf.setFont("Helvetica", 8)
        pdf.drawString(36, 14, customer)
        pdf.drawRightString(width - 36, 14, f"{number} / {total}")

    def content_header(slide, number):
        pdf.setFillColor(red)
        pdf.rect(0, height - 58, 7, 34, fill=1, stroke=0)
        pdf.setFillColor(red)
        pdf.setFont("Helvetica-Bold", 9)
        pdf.drawString(36, height - 38, (slide.get("kicker") or "").upper())
        pdf.setFillColor(ink)
        pdf.setFont("Helvetica-Bold", 20)
        pdf.drawString(36, height - 60, str(slide.get("title") or "")[:90])
        if slide.get("subtitle"):
            pdf.setFillColor(HexColor(MUTED))
            pdf.setFont("Helvetica", 10)
            pdf.drawString(36, height - 76, slide["subtitle"][:110])
        if red_logo:
            logo_w = 92
            logo_h = logo_w * 580 / 1080
            pdf.drawImage(str(red_logo), width - 36 - logo_w, height - 24 - logo_h,
                          logo_w, logo_h, mask="auto", preserveAspectRatio=True)
        pdf.setStrokeColor(HexColor("#EEEEEE"))
        pdf.line(36, height - 90, width - 36, height - 90)
        footer(number)
        return height - 108

    def bars(pairs, x, y, plot_w):
        if not pairs:
            return y
        peak = max(abs(value) for _, value, _ in pairs) or 1
        pdf.setFont("Helvetica-Bold", 9)
        value_w = max((pdf.stringWidth(str(shown), "Helvetica-Bold", 9) for _, _, shown in pairs),
                      default=48)
        label_w = 110 if plot_w < 520 else 168
        row_h = 16 if plot_w < 520 else 18
        bar_max = max(36, plot_w - label_w - value_w - 14)
        for label, value, shown in pairs:
            y -= row_h
            pdf.setFillColor(HexColor("#333333"))
            pdf.setFont("Helvetica", 9)
            pdf.drawRightString(x + label_w - 8, y + 4, str(label)[:28])
            length = max(2, abs(value) / peak * bar_max)
            pdf.setFillColor(red)
            pdf.roundRect(x + label_w, y, length, 12, 2, fill=1, stroke=0)
            pdf.setFillColor(ink)
            pdf.setFont("Helvetica-Bold", 9)
            pdf.drawString(x + label_w + length + 6, y + 3, shown)
        return y - 6

    def vbars(pairs, x, y_top, plot_w, plot_h):
        if not pairs:
            return y_top - plot_h
        peak = max(value for _, value, _ in pairs) or 1
        gap = plot_w / max(len(pairs), 1)
        bar_w = min(28, gap * 0.55)
        base = y_top - plot_h + 18
        pdf.setStrokeColor(HexColor("#E6E6E6"))
        pdf.line(x, base, x + plot_w, base)
        for i, (label, value, _shown) in enumerate(pairs):
            bar_h = max(1, (value / peak) * (plot_h - 28))
            bx = x + i * gap + (gap - bar_w) / 2
            pdf.setFillColor(red)
            pdf.rect(bx, base, bar_w, bar_h, fill=1, stroke=0)
            pdf.setFillColor(HexColor("#777777"))
            pdf.setFont("Helvetica", 8)
            pdf.drawCentredString(bx + bar_w / 2, base - 12, str(label)[:12])
        return y_top - plot_h - 8

    def table(block, x, y, plot_w):
        headers = block.get("headers") or []
        rows = block.get("rows") or []
        numeric = set(block.get("numeric") or [])
        bold_rows = set(block.get("bold") or [])
        if not headers:
            return y
        cols = len(headers)
        num_w = 78
        fixed = num_w * len(numeric)
        text_w = max(40, (plot_w - fixed) / max(cols - len(numeric), 1))
        widths = [num_w if i in numeric else text_w for i in range(cols)]
        scale = plot_w / sum(widths)
        widths = [w * scale for w in widths]
        row_h = 16

        def paint(cells, yy, fill, color, bold, is_header=False):
            pdf.setFillColor(fill)
            pdf.rect(x, yy - 4, plot_w, row_h, fill=1, stroke=0)
            cursor = x
            for i, cell in enumerate(cells):
                pdf.setFillColor(color)
                pdf.setFont("Helvetica-Bold" if bold or is_header else "Helvetica", 8)
                text = str(cell)
                limit = widths[i] - 8
                while text and pdf.stringWidth(text, "Helvetica", 8) > limit and len(text) > 1:
                    text = text[:-2] + "…" if len(text) > 2 else text[:-1]
                if i in numeric:
                    pdf.drawRightString(cursor + widths[i] - 4, yy, text)
                else:
                    pdf.drawString(cursor + 4, yy, text)
                cursor += widths[i]

        y -= row_h
        paint(headers, y, ink, white, True, True)
        for r, row in enumerate(rows):
            y -= row_h
            fill = HexColor("#F3F3F3") if r in bold_rows else (HexColor(ZEBRA) if r % 2 else white)
            paint(row, y, fill, ink, r in bold_rows)
        return y - 8

    def lede(text, x, y, plot_w):
        lines = wrap(text, "Helvetica", 10, plot_w - 16)[:3]
        box_h = 8 + 13 * len(lines)
        pdf.setFillColor(HexColor(PALE))
        pdf.rect(x, y - box_h, plot_w, box_h, fill=1, stroke=0)
        pdf.setFillColor(red)
        pdf.rect(x, y - box_h, 4, box_h, fill=1, stroke=0)
        pdf.setFillColor(HexColor("#333333"))
        pdf.setFont("Helvetica", 10)
        cursor = y - 16
        for line in lines:
            pdf.drawString(x + 12, cursor, line)
            cursor -= 13
        return y - box_h - 10

    def paint_simple(blocks, x, y, w, title=""):
        """Draw a short chart or table into one column. Returns the new y."""
        if title:
            pdf.setFillColor(ink)
            pdf.setFont("Helvetica-Bold", 11)
            pdf.drawString(x, y - 2, str(title)[:52])
            y -= 16
        for block in blocks or []:
            kind = block.get("type")
            if kind == "lede":
                y = lede(block.get("text") or "", x, y, w)
            elif kind == "bars":
                y = bars(block.get("pairs") or [], x, y, w)
            elif kind == "vbars":
                y = vbars(block.get("pairs") or [], x, y, w, 168)
            elif kind == "table":
                y = table(block, x, y, w)
            elif kind == "points":
                for item in block.get("items") or []:
                    pdf.setFillColor(red if item.get("area") in ("Spend", "Trend") else ink)
                    pdf.roundRect(x, y - 14, 64, 14, 2, fill=1, stroke=0)
                    pdf.setFillColor(white)
                    pdf.setFont("Helvetica-Bold", 7)
                    pdf.drawCentredString(x + 32, y - 10, (item.get("area") or "")[:10].upper())
                    pdf.setFillColor(ink)
                    pdf.setFont("Helvetica", 9)
                    lines = wrap(item.get("text") or "", "Helvetica", 9, w - 74)
                    pdf.drawString(x + 70, y - 10, lines[0] if lines else "")
                    y -= 16
                    for extra in lines[1:2]:
                        pdf.drawString(x + 70, y - 2, extra)
                        y -= 11
                    y -= 2
        return y

    for number, slide in enumerate(slides, start=1):
        if slide.get("kind") == "title":
            pdf.setFillColor(ink)
            pdf.rect(0, 0, width, height, fill=1, stroke=0)
            if white_logo:
                logo_w = 150
                logo_h = logo_w * 580 / 1080
                pdf.drawImage(str(white_logo), 56, height - 70 - logo_h, logo_w, logo_h,
                              mask="auto", preserveAspectRatio=True)
            pdf.setFillColor(white)
            pdf.setFont("Helvetica", 11)
            pdf.drawString(220, height - 108, "CLOUD TAM")
            if slide.get("closing"):
                pdf.setFont("Helvetica-Bold", 36)
                pdf.drawString(56, height - 250, "Thank you")
                pdf.setFillColor(HexColor("#FFB3B3"))
                pdf.setFont("Helvetica", 10)
                pdf.drawString(56, height - 290, "CUSTOMER")
                pdf.setFillColor(white)
                pdf.setFont("Helvetica-Bold", 14)
                pdf.drawString(56, height - 308, slide.get("customer") or customer)
                pdf.setFillColor(HexColor("#FFB3B3"))
                pdf.setFont("Helvetica", 10)
                pdf.drawString(320, height - 290, "PERIOD")
                pdf.setFillColor(white)
                pdf.setFont("Helvetica-Bold", 14)
                pdf.drawString(320, height - 308, slide.get("period") or "")
            else:
                pdf.setFillColor(HexColor("#FFB3B3"))
                pdf.setFont("Helvetica-Bold", 12)
                pdf.drawString(56, height - 230, "AZURE TAM CADENCE REVIEW")
                pdf.setFillColor(white)
                pdf.setFont("Helvetica-Bold", 32)
                cursor = height - 270
                for line in wrap(slide.get("customer") or customer, "Helvetica-Bold", 32, width - 140)[:2]:
                    pdf.drawString(56, cursor, line)
                    cursor -= 38
                pdf.setFillColor(HexColor("#FFB3B3"))
                pdf.setFont("Helvetica", 9)
                pdf.drawString(56, cursor - 16, "PERIOD")
                pdf.drawString(240, cursor - 16, "PREPARED")
                pdf.setFillColor(white)
                pdf.setFont("Helvetica-Bold", 13)
                pdf.drawString(56, cursor - 34, slide.get("period") or "")
                pdf.drawString(240, cursor - 34, slide.get("prepared") or "")
                pdf.setFillColor(HexColor("#DDDDDD"))
                pdf.setFont("Helvetica", 10)
                pdf.drawString(56, 48, slide.get("foot") or "")
            pdf.showPage()
            continue

        y = content_header(slide, number)
        left, plot_w = 36, width - 72
        for block in slide.get("blocks") or []:
            kind = block.get("type")
            if kind == "lede":
                y = lede(block.get("text") or "", left, y, plot_w)
            elif kind == "bars":
                if block.get("caption"):
                    pdf.setFillColor(ink)
                    pdf.setFont("Helvetica-Bold", 11)
                    pdf.drawString(left, y - 4, block["caption"])
                    y -= 18
                y = bars(block.get("pairs") or [], left, y, plot_w)
            elif kind == "vbars":
                if block.get("caption"):
                    pdf.setFillColor(ink)
                    pdf.setFont("Helvetica-Bold", 11)
                    pdf.drawString(left, y - 4, block["caption"])
                    y -= 16
                y = vbars(block.get("pairs") or [], left, y, min(plot_w, 460), 210)
            elif kind == "table":
                y = table(block, left, y, plot_w)
            elif kind == "kpi":
                pdf.setFillColor(white)
                pdf.setStrokeColor(HexColor("#E6E6E6"))
                pdf.setLineWidth(1)
                pdf.roundRect(left, y - 110, 280, 100, 4, fill=1, stroke=1)
                pdf.setFillColor(red)
                pdf.rect(left, y - 14, 280, 4, fill=1, stroke=0)
                pdf.setFillColor(HexColor("#777777"))
                pdf.setFont("Helvetica-Bold", 9)
                pdf.drawString(left + 14, y - 32, (block.get("label") or "").upper())
                pdf.setFillColor(ink)
                pdf.setFont("Helvetica-Bold", 22)
                pdf.drawString(left + 14, y - 60, block.get("value") or "")
                pdf.setFillColor(HexColor(MUTED))
                pdf.setFont("Helvetica", 9)
                cursor = y - 80
                for line in wrap(block.get("sub") or "", "Helvetica", 9, 250)[:2]:
                    pdf.drawString(left + 14, cursor, line)
                    cursor -= 12
                y -= 124
            elif kind == "columns":
                gap = 18
                half = (plot_w - gap) / 2
                left_y = paint_simple(block.get("left"), left, y, half, block.get("left_title") or "")
                right_y = paint_simple(block.get("right"), left + half + gap, y, half,
                                       block.get("right_title") or "")
                y = min(left_y, right_y) - 6
            elif kind == "kpis":
                cards = block.get("cards") or []
                cols = min(len(cards), 6) if len(cards) >= 4 else max(min(3, len(cards)), 1)
                gap = 10
                card_w = (plot_w - gap * (cols - 1)) / cols
                card_h = 62 if cols >= 4 else 78
                for i, card in enumerate(cards):
                    col, row = i % cols, i // cols
                    cx = left + col * (card_w + gap)
                    cy = y - (row + 1) * (card_h + gap) + gap
                    tone = card.get("tone") or ""
                    pdf.setFillColor(white)
                    pdf.setStrokeColor(HexColor("#E6E6E6"))
                    pdf.roundRect(cx, cy, card_w, card_h, 4, fill=1, stroke=1)
                    pdf.setFillColor(red)
                    pdf.rect(cx, cy + card_h - 4, card_w, 4, fill=1, stroke=0)
                    pdf.setFillColor(HexColor("#777777"))
                    pdf.setFont("Helvetica-Bold", 8)
                    pdf.drawString(cx + 10, cy + card_h - 20, (card.get("label") or "").upper()[:42])
                    value_color = HexColor("#B00000") if tone == "up" else HexColor("#1E7B34") if tone == "down" else ink
                    pdf.setFillColor(value_color)
                    pdf.setFont("Helvetica-Bold", 16)
                    pdf.drawString(cx + 10, cy + 28, str(card.get("value") or "")[:28])
                    pdf.setFillColor(HexColor("#888888"))
                    pdf.setFont("Helvetica", 8)
                    sub = str(card.get("sub") or "")
                    limit = card_w - 18
                    while sub and pdf.stringWidth(sub, "Helvetica", 8) > limit and len(sub) > 1:
                        sub = sub[:-1]
                    pdf.drawString(cx + 10, cy + 12, sub)
                rows_n = (len(cards) + cols - 1) // cols
                y -= rows_n * (card_h + gap) + 6
            elif kind == "points":
                for item in block.get("items") or []:
                    pdf.setFillColor(red if item.get("area") in ("Spend", "Trend") else ink)
                    pdf.roundRect(left, y - 16, 78, 16, 2, fill=1, stroke=0)
                    pdf.setFillColor(white)
                    pdf.setFont("Helvetica-Bold", 8)
                    pdf.drawCentredString(left + 39, y - 12, (item.get("area") or "")[:12].upper())
                    pdf.setFillColor(ink)
                    pdf.setFont("Helvetica", 11)
                    lines = wrap(item.get("text") or "", "Helvetica", 11, plot_w - 96)
                    pdf.drawString(left + 88, y - 12, lines[0])
                    y -= 22
                    for extra in lines[1:2]:
                        pdf.drawString(left + 88, y - 2, extra)
                        y -= 14
                    y -= 4
            elif kind == "split":
                y = lede(block.get("lede") or "", left, y, plot_w)
                half = (plot_w - 16) / 2
                saved = y
                for title, pairs, empty, origin in (
                        (block.get("left_title"), block.get("left") or [], block.get("left_empty"), left),
                        (block.get("right_title"), block.get("right") or [], block.get("right_empty"), left + half + 16)):
                    pdf.setFillColor(ink)
                    pdf.setFont("Helvetica-Bold", 11)
                    pdf.drawString(origin, y - 2, title or "")
                    column_y = y - 16
                    if pairs:
                        column_y = bars(pairs, origin, column_y, half)
                    else:
                        pdf.setFillColor(HexColor(MUTED))
                        pdf.setFont("Helvetica", 10)
                        pdf.drawString(origin, column_y - 14, empty or "")
                        column_y -= 20
                    saved = min(saved, column_y)
                y = saved
            elif kind == "agenda":
                groups = block.get("groups") or []
                cols = min(4, max(len(groups), 1))
                gap = 12
                card_w = (plot_w - gap * (cols - 1)) / cols
                for i, group in enumerate(groups):
                    col, row = i % cols, i // cols
                    cx = left + col * (card_w + gap)
                    items = group.get("items") or []
                    card_h = 36 + 13 * min(len(items), 8)
                    cy = y - (row + 1) * (card_h + gap) + gap
                    pdf.setStrokeColor(HexColor("#EEEEEE"))
                    pdf.setFillColor(white)
                    pdf.roundRect(cx, cy, card_w, card_h, 4, fill=1, stroke=1)
                    pdf.setFillColor(red)
                    pdf.rect(cx, cy + card_h - 4, card_w, 4, fill=1, stroke=0)
                    pdf.setFillColor(red)
                    pdf.setFont("Helvetica-Bold", 8)
                    pdf.drawString(cx + 10, cy + card_h - 20, f"{i + 1:02d}")
                    pdf.setFillColor(ink)
                    pdf.setFont("Helvetica-Bold", 12)
                    pdf.drawString(cx + 10, cy + card_h - 36, str(group.get("name") or "")[:22])
                    pdf.setFillColor(HexColor("#444444"))
                    pdf.setFont("Helvetica", 9)
                    line_y = cy + card_h - 52
                    for item in items[:8]:
                        pdf.drawString(cx + 16, line_y, "• " + str(item)[:32])
                        line_y -= 13
                y -= 20
        pdf.showPage()
    pdf.save()
    return out


def write_pptx(path, slides, customer):
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Emu, Inches, Pt

    slides = _expand(slides)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = f"{customer} Azure TAM Cadence Review"
    blank = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]
    white_logo, red_logo = _logo(WHITE_LOGO), _logo(RED_LOGO)

    def rgb(value):
        value = value.lstrip("#")
        return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))

    def fill(shape, color):
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(color)
        shape.line.fill.background()

    def text(slide, left, top, width, height, value, size=14, bold=False, color=INK,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
        shape = slide.shapes.add_textbox(left, top, width, height)
        frame = shape.text_frame
        frame.word_wrap = True
        frame.auto_size = None
        frame.margin_left = Emu(0)
        frame.margin_right = Emu(0)
        frame.margin_top = Emu(0)
        try:
            frame._txBody.bodyPr.set("anchor", {MSO_ANCHOR.MIDDLE: "ctr",
                                                MSO_ANCHOR.BOTTOM: "b"}.get(anchor, "t"))
        except Exception:
            pass
        paragraph = frame.paragraphs[0]
        paragraph.alignment = align
        paragraph.text = "" if value is None else str(value)
        paragraph.font.size = Pt(size)
        paragraph.font.bold = bold
        paragraph.font.color.rgb = rgb(color)
        paragraph.font.name = "Calibri"
        return shape

    def background(slide, color):
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = rgb(color)

    def picture(slide, logo, left, top, width):
        if logo:
            slide.shapes.add_picture(str(logo), left, top, width=width)

    total = len(slides)
    for number, slide_info in enumerate(slides, start=1):
        slide = prs.slides.add_slide(blank)
        if slide_info.get("kind") == "title":
            background(slide, INK)
            picture(slide, white_logo, Inches(0.7), Inches(0.55), Inches(2.05))
            text(slide, Inches(2.9), Inches(0.85), Inches(3), Inches(0.4), "CLOUD TAM",
                 size=14, color="#FFFFFF")
            if slide_info.get("closing"):
                text(slide, Inches(0.7), Inches(2.6), Inches(10), Inches(0.8), "Thank you",
                     size=40, bold=True, color="#FFFFFF")
                text(slide, Inches(0.7), Inches(3.7), Inches(2), Inches(0.25), "CUSTOMER",
                     size=11, color="#FFB3B3")
                text(slide, Inches(0.7), Inches(3.95), Inches(4), Inches(0.4),
                     slide_info.get("customer") or customer, size=18, bold=True, color="#FFFFFF")
                text(slide, Inches(5.2), Inches(3.7), Inches(2), Inches(0.25), "PERIOD",
                     size=11, color="#FFB3B3")
                text(slide, Inches(5.2), Inches(3.95), Inches(5), Inches(0.4),
                     slide_info.get("period") or "", size=18, bold=True, color="#FFFFFF")
            else:
                text(slide, Inches(0.7), Inches(2.35), Inches(10), Inches(0.35),
                     "AZURE TAM CADENCE REVIEW", size=14, bold=True, color="#FFB3B3")
                text(slide, Inches(0.7), Inches(2.75), Inches(11), Inches(1.3),
                     slide_info.get("customer") or customer, size=36, bold=True, color="#FFFFFF")
                text(slide, Inches(0.7), Inches(4.3), Inches(1.5), Inches(0.25), "PERIOD",
                     size=11, color="#FFB3B3")
                text(slide, Inches(0.7), Inches(4.55), Inches(3.2), Inches(0.35),
                     slide_info.get("period") or "", size=16, bold=True, color="#FFFFFF")
                text(slide, Inches(4.2), Inches(4.3), Inches(1.5), Inches(0.25), "PREPARED",
                     size=11, color="#FFB3B3")
                text(slide, Inches(4.2), Inches(4.55), Inches(3), Inches(0.35),
                     slide_info.get("prepared") or "", size=16, bold=True, color="#FFFFFF")
                text(slide, Inches(0.7), Inches(6.7), Inches(10), Inches(0.3),
                     slide_info.get("foot") or "", size=12, color="#DDDDDD")
            continue

        background(slide, "#FFFFFF")
        accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(0.32), Inches(0.08), Inches(0.48))
        fill(accent, RED)
        text(slide, Inches(0.48), Inches(0.28), Inches(9), Inches(0.28),
             (slide_info.get("kicker") or "").upper(), size=12, bold=True, color=RED)
        text(slide, Inches(0.48), Inches(0.52), Inches(10), Inches(0.42),
             slide_info.get("title") or "", size=26, bold=True, color=INK)
        if slide_info.get("subtitle"):
            text(slide, Inches(0.48), Inches(0.96), Inches(10), Inches(0.28),
                 slide_info["subtitle"], size=13, color=MUTED)
        picture(slide, red_logo, Inches(11.55), Inches(0.22), Inches(1.25))
        rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.48), Inches(1.28),
                                      Inches(12.35), Inches(0.01))
        fill(rule, "#EEEEEE")
        text(slide, Inches(0.48), Inches(7.12), Inches(8), Inches(0.24), customer, size=10, color="#888888")
        text(slide, Inches(10.4), Inches(7.12), Inches(2.4), Inches(0.24), f"{number} / {total}",
             size=10, color="#888888", align=PP_ALIGN.RIGHT)

        top = Inches(1.42)
        left = Inches(0.48)
        wide = Inches(12.35)

        for block in slide_info.get("blocks") or []:
            kind = block.get("type")
            if kind == "lede":
                box_h = Inches(0.48)
                panel = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, wide, box_h)
                fill(panel, PALE)
                mark = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, Inches(0.06), box_h)
                fill(mark, RED)
                text(slide, left + Inches(0.16), top + Inches(0.06), wide - Inches(0.24), box_h,
                     block.get("text") or "", size=13, color="#333333")
                top += box_h + Inches(0.12)
            elif kind == "bars":
                if block.get("caption"):
                    text(slide, left, top, wide, Inches(0.28), block["caption"], size=13, bold=True)
                    top += Inches(0.28)
                # bars_at uses `left` when origin == the value passed as a sentinel. Call directly.
                pairs = block.get("pairs") or []
                if pairs:
                    peak = max(abs(value) for _, value, _ in pairs) or 1
                    label_w = Inches(2.5)
                    row_h = Inches(0.30)
                    bar_max = wide - label_w - Inches(1.2)
                    for label, value, shown in pairs:
                        text(slide, left, top, label_w - Inches(0.1), row_h, str(label)[:34],
                             size=12, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
                        length = max(Inches(0.05), int(abs(value) / peak * bar_max))
                        rect = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                                      left + label_w, top + Inches(0.06), length, Inches(0.16))
                        fill(rect, RED)
                        text(slide, left + label_w + length + Inches(0.08), top, Inches(1.1), row_h,
                             shown, size=12, bold=True, anchor=MSO_ANCHOR.MIDDLE)
                        top += row_h
            elif kind == "vbars":
                pairs = block.get("pairs") or []
                if block.get("caption"):
                    text(slide, left, top, wide, Inches(0.26), block["caption"], size=13, bold=True)
                    top += Inches(0.28)
                if pairs:
                    peak = max(value for _, value, _ in pairs) or 1
                    plot_w, plot_h = Inches(8.5), Inches(3.3)
                    gap = plot_w / len(pairs)
                    bar_w = min(Inches(0.42), int(gap * 0.55))
                    base = top + plot_h
                    axis = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, base, plot_w, Inches(0.015))
                    fill(axis, "#E6E6E6")
                    for i, (label, value, _shown) in enumerate(pairs):
                        bar_h = max(Inches(0.04), int((value / peak) * (plot_h - Inches(0.15))))
                        x = left + int(i * gap + (gap - bar_w) / 2)
                        rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, base - bar_h, bar_w, bar_h)
                        fill(rect, RED)
                        text(slide, x - Inches(0.15), base + Inches(0.04), bar_w + Inches(0.3), Inches(0.24),
                             str(label)[:10], size=10, color="#777777", align=PP_ALIGN.CENTER)
                    top = base + Inches(0.4)
            elif kind == "table":
                headers = block.get("headers") or []
                rows = block.get("rows") or []
                if not headers:
                    continue
                numeric = set(block.get("numeric") or [])
                bold_rows = set(block.get("bold") or [])
                shape = slide.shapes.add_table(len(rows) + 1, len(headers), left, top, wide,
                                               Inches(0.28) * (len(rows) + 1))
                table_shape = shape.table
                for r in range(len(rows) + 1):
                    table_shape.rows[r].height = Inches(0.28)
                for c, header in enumerate(headers):
                    cell = table_shape.cell(0, c)
                    cell.text = str(header)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = rgb(INK)
                    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                    for paragraph in cell.text_frame.paragraphs:
                        paragraph.font.size = Pt(11)
                        paragraph.font.bold = True
                        paragraph.font.color.rgb = rgb("#FFFFFF")
                        paragraph.font.name = "Calibri"
                        paragraph.alignment = PP_ALIGN.RIGHT if c in numeric else PP_ALIGN.LEFT
                for r, row in enumerate(rows, start=1):
                    for c, value in enumerate(row):
                        cell = table_shape.cell(r, c)
                        cell.text = str(value)
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = rgb("#F3F3F3" if (r - 1) in bold_rows
                                                       else ZEBRA if r % 2 == 0 else "#FFFFFF")
                        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                        for paragraph in cell.text_frame.paragraphs:
                            paragraph.font.size = Pt(11)
                            paragraph.font.bold = (r - 1) in bold_rows
                            paragraph.font.color.rgb = rgb(INK)
                            paragraph.font.name = "Calibri"
                            paragraph.alignment = PP_ALIGN.RIGHT if c in numeric else PP_ALIGN.LEFT
                top += Inches(0.28) * (len(rows) + 1) + Inches(0.12)
            elif kind == "kpi":
                card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, Inches(4.4), Inches(1.45))
                fill(card, "#FFFFFF")
                card.line.color.rgb = rgb("#E6E6E6")
                bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, Inches(4.4), Inches(0.06))
                fill(bar, RED)
                text(slide, left + Inches(0.18), top + Inches(0.16), Inches(4), Inches(0.24),
                     (block.get("label") or "").upper(), size=11, bold=True, color="#777777")
                text(slide, left + Inches(0.18), top + Inches(0.42), Inches(4), Inches(0.42),
                     block.get("value") or "", size=26, bold=True)
                text(slide, left + Inches(0.18), top + Inches(0.9), Inches(4), Inches(0.42),
                     block.get("sub") or "", size=12, color=MUTED)
                top += Inches(1.6)
            elif kind == "columns":
                gap = Inches(0.22)
                half = int((wide - gap) / 2)

                def paint_side(blocks, origin, title):
                    y = top
                    if title:
                        text(slide, origin, y, half, Inches(0.24), title, size=13, bold=True)
                        y += Inches(0.26)
                    for piece in blocks or []:
                        pk = piece.get("type")
                        if pk == "lede":
                            text(slide, origin, y, half, Inches(0.42), piece.get("text") or "",
                                 size=11, color="#333333")
                            y += Inches(0.46)
                        elif pk == "bars":
                            pairs = piece.get("pairs") or []
                            if not pairs:
                                continue
                            peak = max(abs(value) for _, value, _ in pairs) or 1
                            label_w = Inches(1.65)
                            bar_max = max(int(Inches(0.4)), int(half - label_w - Inches(0.9)))
                            for label, value, shown in pairs:
                                text(slide, origin, y, label_w - Inches(0.05), Inches(0.24),
                                     str(label)[:20], size=10, align=PP_ALIGN.RIGHT,
                                     anchor=MSO_ANCHOR.MIDDLE)
                                length = max(Inches(0.04), int(abs(value) / peak * bar_max))
                                rect = slide.shapes.add_shape(
                                    MSO_SHAPE.ROUNDED_RECTANGLE, origin + label_w,
                                    y + Inches(0.05), length, Inches(0.13))
                                fill(rect, RED)
                                text(slide, origin + label_w + length + Inches(0.04), y,
                                     Inches(0.85), Inches(0.24), shown, size=10, bold=True,
                                     anchor=MSO_ANCHOR.MIDDLE)
                                y += Inches(0.24)
                        elif pk == "vbars":
                            pairs = piece.get("pairs") or []
                            if not pairs:
                                continue
                            peak = max(value for _, value, _ in pairs) or 1
                            plot_h = Inches(2.15)
                            step = half / len(pairs)
                            bar_w = min(Inches(0.28), int(step * 0.5))
                            base = y + plot_h
                            axis = slide.shapes.add_shape(
                                MSO_SHAPE.RECTANGLE, origin, base, half, Inches(0.012))
                            fill(axis, "#E6E6E6")
                            for i, (label, value, _shown) in enumerate(pairs):
                                bar_h = max(Inches(0.04), int((value / peak) * (plot_h - Inches(0.15))))
                                x = origin + int(i * step + (step - bar_w) / 2)
                                rect = slide.shapes.add_shape(
                                    MSO_SHAPE.RECTANGLE, x, base - bar_h, bar_w, bar_h)
                                fill(rect, RED)
                                text(slide, x - Inches(0.06), base + Inches(0.02),
                                     bar_w + Inches(0.12), Inches(0.2), str(label)[:8],
                                     size=9, color="#777777", align=PP_ALIGN.CENTER)
                            y = base + Inches(0.26)
                        elif pk == "table":
                            headers = piece.get("headers") or []
                            rows = piece.get("rows") or []
                            if not headers:
                                continue
                            numeric = set(piece.get("numeric") or [])
                            bold_rows = set(piece.get("bold") or [])
                            shape = slide.shapes.add_table(
                                len(rows) + 1, len(headers), origin, y, half,
                                Inches(0.24) * (len(rows) + 1))
                            grid = shape.table
                            for r in range(len(rows) + 1):
                                grid.rows[r].height = Inches(0.24)
                            for c, header in enumerate(headers):
                                cell = grid.cell(0, c)
                                cell.text = str(header)
                                cell.fill.solid()
                                cell.fill.fore_color.rgb = rgb(INK)
                                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                                for paragraph in cell.text_frame.paragraphs:
                                    paragraph.font.size = Pt(9)
                                    paragraph.font.bold = True
                                    paragraph.font.color.rgb = rgb("#FFFFFF")
                                    paragraph.font.name = "Calibri"
                                    paragraph.alignment = PP_ALIGN.RIGHT if c in numeric else PP_ALIGN.LEFT
                            for r, row in enumerate(rows, start=1):
                                for c, value in enumerate(row):
                                    cell = grid.cell(r, c)
                                    cell.text = str(value)
                                    cell.fill.solid()
                                    cell.fill.fore_color.rgb = rgb(
                                        "#F3F3F3" if (r - 1) in bold_rows else ZEBRA if r % 2 == 0 else "#FFFFFF")
                                    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                                    for paragraph in cell.text_frame.paragraphs:
                                        paragraph.font.size = Pt(9)
                                        paragraph.font.bold = (r - 1) in bold_rows
                                        paragraph.font.color.rgb = rgb(INK)
                                        paragraph.font.name = "Calibri"
                                        paragraph.alignment = PP_ALIGN.RIGHT if c in numeric else PP_ALIGN.LEFT
                            y += Inches(0.24) * (len(rows) + 1) + Inches(0.06)
                        elif pk == "points":
                            for item in piece.get("items") or []:
                                area = item.get("area") or ""
                                pill = slide.shapes.add_shape(
                                    MSO_SHAPE.ROUNDED_RECTANGLE, origin, y, Inches(0.9), Inches(0.24))
                                fill(pill, RED if area in ("Spend", "Trend") else INK)
                                text(slide, origin, y, Inches(0.9), Inches(0.24), area.upper(),
                                     size=8, bold=True, color="#FFFFFF", align=PP_ALIGN.CENTER,
                                     anchor=MSO_ANCHOR.MIDDLE)
                                text(slide, origin + Inches(0.98), y, half - Inches(0.98), Inches(0.3),
                                     item.get("text") or "", size=11, anchor=MSO_ANCHOR.MIDDLE)
                                y += Inches(0.32)
                    return y

                top = max(
                    paint_side(block.get("left"), left, block.get("left_title") or ""),
                    paint_side(block.get("right"), left + half + gap, block.get("right_title") or "")) + Inches(0.06)
            elif kind == "kpis":
                cards = block.get("cards") or []
                across = min(len(cards), 6) if len(cards) >= 4 else 3
                gap = Inches(0.12)
                card_w = int((wide - gap * (max(across, 1) - 1)) / max(across, 1))
                card_h = Inches(0.92) if across >= 4 else Inches(1.15)
                for i, card_info in enumerate(cards):
                    col, row = i % across, i // across
                    x = left + col * (card_w + gap)
                    y = top + row * (card_h + gap)
                    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, card_w, card_h)
                    fill(card, "#FFFFFF")
                    card.line.color.rgb = rgb("#E6E6E6")
                    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, card_w, Inches(0.06))
                    fill(bar, RED)
                    tone = card_info.get("tone") or ""
                    value_color = "#B00000" if tone == "up" else "#1E7B34" if tone == "down" else INK
                    text(slide, x + Inches(0.14), y + Inches(0.12), card_w - Inches(0.2), Inches(0.22),
                         (card_info.get("label") or "").upper(), size=10, bold=True, color="#777777")
                    text(slide, x + Inches(0.14), y + Inches(0.36), card_w - Inches(0.2), Inches(0.4),
                         card_info.get("value") or "", size=20, bold=True, color=value_color)
                    text(slide, x + Inches(0.14), y + Inches(0.78), card_w - Inches(0.2), Inches(0.28),
                         card_info.get("sub") or "", size=11, color="#888888")
                rows_n = (len(cards) + across - 1) // max(across, 1)
                top += rows_n * (card_h + gap)
            elif kind == "points":
                for item in block.get("items") or []:
                    area = item.get("area") or ""
                    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, Inches(1.15), Inches(0.28))
                    fill(pill, RED if area in ("Spend", "Trend") else INK)
                    text(slide, left, top, Inches(1.15), Inches(0.28), area.upper(), size=10, bold=True,
                         color="#FFFFFF", align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
                    text(slide, left + Inches(1.3), top, wide - Inches(1.3), Inches(0.36),
                         item.get("text") or "", size=14, anchor=MSO_ANCHOR.MIDDLE)
                    top += Inches(0.42)
            elif kind == "split":
                box_h = Inches(0.46)
                panel = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, wide, box_h)
                fill(panel, PALE)
                mark = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, Inches(0.06), box_h)
                fill(mark, RED)
                text(slide, left + Inches(0.16), top + Inches(0.08), wide - Inches(0.24), Inches(0.32),
                     block.get("lede") or "", size=13, color="#333333")
                top += box_h + Inches(0.14)
                column_w = Inches(6.0)
                for offset, title, pairs, empty in (
                        (0, block.get("left_title"), block.get("left") or [], block.get("left_empty")),
                        (Inches(6.35), block.get("right_title"), block.get("right") or [], block.get("right_empty"))):
                    text(slide, left + offset, top, column_w, Inches(0.26), title or "", size=14, bold=True)
                    y = top + Inches(0.30)
                    if not pairs:
                        text(slide, left + offset, y, column_w, Inches(0.3), empty or "", size=12, color=MUTED)
                        continue
                    peak = max(abs(value) for _, value, _ in pairs) or 1
                    label_w = Inches(2.15)
                    for label, value, shown in pairs:
                        text(slide, left + offset, y, label_w, Inches(0.28), str(label)[:24],
                             size=11, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
                        length = max(Inches(0.05), int(abs(value) / peak * Inches(2.4)))
                        rect = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                                      left + offset + label_w, y + Inches(0.06),
                                                      length, Inches(0.14))
                        fill(rect, RED)
                        text(slide, left + offset + label_w + length + Inches(0.06), y, Inches(0.9),
                             Inches(0.28), shown, size=11, bold=True, anchor=MSO_ANCHOR.MIDDLE)
                        y += Inches(0.28)
                top += Inches(2.2)
            elif kind == "agenda":
                groups = block.get("groups") or []
                cols = min(4, max(len(groups), 1))
                gap = Inches(0.16)
                card_w = int((wide - gap * (cols - 1)) / cols)
                for i, group in enumerate(groups):
                    col, row = i % cols, i // cols
                    items = (group.get("items") or [])[:8]
                    card_h = Inches(0.7) + Inches(0.22) * len(items)
                    x = left + col * (card_w + gap)
                    y = top + row * (Inches(2.4))
                    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, card_w, card_h)
                    fill(card, "#FFFFFF")
                    card.line.color.rgb = rgb("#EEEEEE")
                    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, card_w, Inches(0.06))
                    fill(bar, RED)
                    text(slide, x + Inches(0.12), y + Inches(0.1), card_w - Inches(0.2), Inches(0.2),
                         f"{i + 1:02d}", size=11, bold=True, color=RED)
                    text(slide, x + Inches(0.12), y + Inches(0.30), card_w - Inches(0.2), Inches(0.28),
                         group.get("name") or "", size=16, bold=True)
                    body = text(slide, x + Inches(0.12), y + Inches(0.62), card_w - Inches(0.2),
                                Inches(0.22) * max(len(items), 1),
                                ("• " + items[0]) if items else "", size=12, color="#444444")
                    frame = body.text_frame
                    for item in items[1:]:
                        paragraph = frame.add_paragraph()
                        paragraph.text = "• " + item
                        paragraph.font.size = Pt(12)
                        paragraph.font.color.rgb = rgb("#444444")
                        paragraph.font.name = "Calibri"
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return out
