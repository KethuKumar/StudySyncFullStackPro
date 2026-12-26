from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image, ImageDraw, ImageFont
import re

ROOT = Path(r"D:\study\projects\StudySync")
TMP = ROOT / "tmp" / "thesis_assets"
TMP.mkdir(parents=True, exist_ok=True)
OUT = ROOT / "StudySync_Project_Report.docx"
BOOKMARK_ID = 0

FONT = r"C:\Windows\Fonts\times.ttf"
FONT_BOLD = r"C:\Windows\Fonts\timesbd.ttf"
FONT_ITALIC = r"C:\Windows\Fonts\timesi.ttf"
UI_FONT = r"C:\Windows\Fonts\arial.ttf"
UI_BOLD = r"C:\Windows\Fonts\arialbd.ttf"


def set_cell_shading(cell, fill="E7E6E6"):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_margins(cell, top=80, start=90, bottom=80, end=90):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def set_page_border(section):
    sect_pr = section._sectPr
    borders = sect_pr.find(qn("w:pgBorders"))
    if borders is None:
        borders = OxmlElement("w:pgBorders")
        sect_pr.append(borders)
    borders.set(qn("w:offsetFrom"), "page")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "8")
        el.set(qn("w:space"), "18")
        el.set(qn("w:color"), "404040")
        borders.append(el)


def set_page_numbering(section, fmt, start):
    sect_pr = section._sectPr
    node = sect_pr.find(qn("w:pgNumType"))
    if node is None:
        node = OxmlElement("w:pgNumType")
        sect_pr.append(node)
    node.set(qn("w:fmt"), fmt)
    node.set(qn("w:start"), str(start))


def add_page_field(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    r = paragraph.add_run()
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    r._r.addnext(fld)


def slug(text):
    value = re.sub(r"[^A-Za-z0-9]+", "_", text).strip("_")
    return value[:36] or "item"


def add_bookmark(paragraph, name):
    global BOOKMARK_ID
    BOOKMARK_ID += 1
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(BOOKMARK_ID))
    start.set(qn("w:name"), name[:40])
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(BOOKMARK_ID))
    ppr = paragraph._p.pPr
    if ppr is not None:
        ppr.addnext(start)
    else:
        paragraph._p.insert(0, start)
    paragraph._p.append(end)


def add_page_ref(paragraph, bookmark, fallback="1"):
    r = paragraph.add_run()
    set_run_font(r, 10.5)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" PAGEREF {bookmark} \\h "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    value = OxmlElement("w:t")
    value.text = str(fallback)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for item in (begin, instr, separate, value, end):
        r._r.append(item)


def set_cell_page_ref(cell, bookmark, fallback):
    p = cell.paragraphs[0]
    p.text = ""
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_page_ref(p, bookmark, fallback)


def set_run_font(run, size=12, bold=None, italic=None, color=None):
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)


def add_para(doc, text="", align=None, bold=False, italic=False, size=12,
             after=6, before=0, keep=False, indent=0, first=0, style=None):
    p = doc.add_paragraph(style=style)
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.line_spacing = 1.32
    p.paragraph_format.left_indent = Inches(indent)
    p.paragraph_format.first_line_indent = Inches(first)
    p.paragraph_format.keep_together = keep
    r = p.add_run(text)
    set_run_font(r, size=size, bold=bold, italic=italic)
    return p


def add_body(doc, text, first=True):
    return add_para(doc, text, align=WD_ALIGN_PARAGRAPH.JUSTIFY, after=7,
                    first=0.25 if first else 0)


def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.left_indent = Inches(0.28 + 0.22 * level)
    p.paragraph_format.first_line_indent = Inches(-0.16)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.18
    r = p.add_run(text)
    set_run_font(r, 11.5)
    return p


def add_heading(doc, text, level=2):
    p = doc.add_paragraph(style=f"Heading {level}")
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(9 if level == 2 else 5)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.1
    r = p.add_run(text)
    set_run_font(r, 12 if level == 2 else 11.5, bold=True)
    add_bookmark(p, "H_" + slug(text))
    return p


def add_chapter(doc, n, title):
    doc.add_page_break()
    p = add_para(doc, f"CHAPTER {n}", align=WD_ALIGN_PARAGRAPH.CENTER,
                 bold=True, size=14, after=2, keep=True)
    p.paragraph_format.line_spacing = 1.1
    p = add_para(doc, title.upper(), align=WD_ALIGN_PARAGRAPH.CENTER,
                 bold=True, size=14, after=13, keep=True)
    p.paragraph_format.line_spacing = 1.1
    add_bookmark(p, f"H_Chapter{n}")


def add_table(doc, caption, headers, rows, widths=None, font_size=9.5):
    cp = add_para(doc, caption, align=WD_ALIGN_PARAGRAPH.CENTER,
                  bold=True, size=10, before=5, after=4, keep=True)
    cp.paragraph_format.line_spacing = 1.0
    if re.match(r"Table \d+\.\d+", caption):
        add_bookmark(cp, "T_" + slug(caption))
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    table.autofit = False
    if widths:
        for row in table.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Inches(w)
    hdr = table.rows[0]
    set_repeat_table_header(hdr)
    for i, text in enumerate(headers):
        cell = hdr.cells[i]
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_margins(cell)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(str(text))
        set_run_font(r, font_size, bold=True)
    for values in rows:
        cells = table.add_row().cells
        for i, value in enumerate(values):
            if widths:
                cells[i].width = Inches(widths[i])
            cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
            set_cell_margins(cells[i])
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            r = p.add_run(str(value))
            set_run_font(r, font_size)
    doc.add_paragraph().paragraph_format.space_after = Pt(1)
    return table


def add_figure(doc, number, caption, path, width=6.25):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(path), width=Inches(width))
    cp = add_para(doc, f"Fig. {number} {caption}", align=WD_ALIGN_PARAGRAPH.CENTER,
                  bold=True, size=9.5, after=7, keep=True)
    cp.paragraph_format.line_spacing = 1.0
    add_bookmark(cp, "F_" + slug(f"Figure {number} {caption}"))


def image_font(path, size, bold=False):
    f = UI_BOLD if bold else UI_FONT
    try:
        return ImageFont.truetype(f, size)
    except OSError:
        return ImageFont.load_default()


def wrap(draw, text, font, max_width):
    words = text.split()
    lines, current = [], ""
    for word in words:
        trial = (current + " " + word).strip()
        if draw.textbbox((0, 0), trial, font=font)[2] <= max_width or not current:
            current = trial
        else:
            lines.append(current)
            current = word
    if current:
        lines.append(current)
    return lines


def box(draw, xy, title, lines=None, fill="#F7F8FC", outline="#394867",
        title_color="#14213D", font_size=28, body_size=21):
    x1, y1, x2, y2 = xy
    draw.rounded_rectangle(xy, radius=18, fill=fill, outline=outline, width=3)
    tf = image_font(None, font_size, True)
    bf = image_font(None, body_size)
    draw.text((x1 + 18, y1 + 14), title, font=tf, fill=title_color)
    if lines:
        y = y1 + 18 + font_size + 12
        for line in lines:
            for frag in wrap(draw, line, bf, x2-x1-36):
                draw.text((x1 + 18, y), frag, font=bf, fill="#263247")
                y += body_size + 6


def arrow(draw, a, b, label=None, color="#4C5D77", width=4):
    draw.line([a, b], fill=color, width=width)
    import math
    ang = math.atan2(b[1]-a[1], b[0]-a[0])
    size = 16
    p1 = (b[0]-size*math.cos(ang-0.45), b[1]-size*math.sin(ang-0.45))
    p2 = (b[0]-size*math.cos(ang+0.45), b[1]-size*math.sin(ang+0.45))
    draw.polygon([b, p1, p2], fill=color)
    if label:
        mx, my = (a[0]+b[0])//2, (a[1]+b[1])//2
        draw.text((mx+5, my-24), label, font=image_font(None, 17, True), fill="#27364B")


def make_diagrams():
    # 3.1 layered project architecture
    im = Image.new("RGB", (1600, 930), "white")
    d = ImageDraw.Draw(im)
    box(d, (550, 30, 1050, 130), "STUDENTS / TUTORS", ["Desktop or mobile browser"], fill="#EAF2FF")
    box(d, (70, 220, 680, 490), "PRESENTATION LAYER", ["React 19 + Vite", "React Router pages and reusable components", "Redux Toolkit state; Axios API client"], fill="#EEF4FF")
    box(d, (920, 220, 1530, 490), "APPLICATION LAYER", ["Node.js + Express REST routes", "JWT cookie authentication and controllers", "Socket.IO events; PeerJS signaling endpoint"], fill="#F1F7F0")
    box(d, (260, 650, 760, 850), "DATA LAYER", ["MongoDB collections through Mongoose", "Users, groups, resources, quizzes, bookings"], fill="#FFF4E6")
    box(d, (930, 650, 1430, 850), "FILE SERVICE", ["ImageKit stores uploaded files", "MongoDB keeps file metadata and URL"], fill="#FFF4E6")
    arrow(d, (800, 130), (420, 220))
    arrow(d, (680, 355), (920, 355))
    arrow(d, (1120, 490), (650, 650))
    arrow(d, (1320, 490), (1190, 650))
    arrow(d, (920, 280), (680, 280))
    im.save(TMP / "architecture.png")

    # 3.2 use case diagram
    im = Image.new("RGB", (1500, 850), "white")
    d = ImageDraw.Draw(im)
    d.rounded_rectangle((430, 65, 1080, 790), radius=24, fill="#FBFCFE", outline="#51617A", width=3)
    d.text((585, 90), "StudySync system", font=image_font(None, 30, True), fill="#14213D")
    def actor(x, y, label):
        d.ellipse((x-22, y, x+22, y+44), outline="#27364B", width=4)
        d.line((x, y+44, x, y+135), fill="#27364B", width=4)
        d.line((x-50, y+72, x+50, y+72), fill="#27364B", width=4)
        d.line((x, y+135, x-45, y+190), fill="#27364B", width=4)
        d.line((x, y+135, x+45, y+190), fill="#27364B", width=4)
        d.text((x-65, y+205), label, font=image_font(None, 22, True), fill="#14213D")
    actor(180, 300, "Student")
    actor(1320, 280, "Tutor")
    for label, y in [
        ("Register / sign in", 190), ("Create or join group", 280),
        ("Chat and use whiteboard", 370), ("Share resource", 460),
        ("Create / take quiz", 550), ("Join video room", 640),
        ("Update tutor profile", 730)]:
        d.ellipse((535, y, 970, y+58), fill="#EEF4FF", outline="#42536D", width=2)
        d.text((570, y+17), label, font=image_font(None, 20), fill="#17243A")
        if y <= 640:
            d.line((230, 390, 535, y+29), fill="#8090A6", width=2)
        else:
            d.line((1270, 370, 970, y+29), fill="#8090A6", width=2)
    im.save(TMP / "usecase.png")

    # 3.3 context diagram
    im = Image.new("RGB", (1500, 700), "white")
    d = ImageDraw.Draw(im)
    box(d, (40, 230, 350, 430), "Student", ["Account, group", "quiz, file, message"], fill="#EEF4FF")
    box(d, (1150, 230, 1460, 430), "Tutor", ["Profile, skills", "booking requests"], fill="#EEF4FF")
    box(d, (570, 190, 930, 470), "STUDYSYNC", ["Web application", "REST + real-time", "collaboration"], fill="#F1F7F0", font_size=32)
    arrow(d, (350, 280), (570, 280))
    arrow(d, (570, 390), (350, 390))
    arrow(d, (1150, 280), (930, 280))
    arrow(d, (930, 390), (1150, 390))
    box(d, (555, 560, 945, 660), "External services", ["MongoDB, ImageKit, WebRTC peers"], fill="#FFF4E6", font_size=24, body_size=18)
    arrow(d, (750, 470), (750, 560))
    im.save(TMP / "dfd_context.png")

    # 3.4 level 1 DFD
    im = Image.new("RGB", (1600, 980), "white")
    d = ImageDraw.Draw(im)
    box(d, (40, 70, 300, 200), "Student", ["login / study work"], fill="#EEF4FF")
    box(d, (40, 740, 300, 870), "Tutor", ["profile / booking"], fill="#EEF4FF")
    box(d, (420, 40, 780, 205), "1. Authentication", ["register, login, logout", "JWT cookie"], fill="#EFF5FF")
    box(d, (420, 270, 780, 435), "2. Group management", ["create, join, list groups", "membership checks"], fill="#EFF5FF")
    box(d, (420, 510, 780, 675), "3. Study tools", ["chat, whiteboard, video", "quizzes and scores"], fill="#EFF5FF")
    box(d, (420, 755, 780, 920), "4. Tutor and booking", ["profile, tutor list", "create and list bookings"], fill="#EFF5FF")
    box(d, (1040, 70, 1510, 245), "D1 User", ["name, email, password hash", "tutor profile fields"], fill="#FFF4E6")
    box(d, (1040, 335, 1510, 510), "D2 Group and resource", ["members, invite code", "file metadata and URL"], fill="#FFF4E6")
    box(d, (1040, 610, 1510, 785), "D3 Quiz and attempt", ["questions and answer key", "attempt score"], fill="#FFF4E6")
    box(d, (1040, 825, 1510, 950), "D4 Booking", ["tutor, student, times"], fill="#FFF4E6")
    arrow(d, (300, 125), (420, 120))
    arrow(d, (780, 120), (1040, 130))
    arrow(d, (300, 160), (420, 340))
    arrow(d, (780, 350), (1040, 420))
    arrow(d, (300, 185), (420, 590))
    arrow(d, (780, 590), (1040, 695))
    arrow(d, (300, 800), (420, 835))
    arrow(d, (780, 835), (1040, 890))
    im.save(TMP / "dfd_level1.png")

    # 3.5 ER diagram
    im = Image.new("RGB", (1700, 1060), "white")
    d = ImageDraw.Draw(im)
    boxes = {
      "User": (40, 80, 480, 330), "Group": (620, 70, 1070, 310),
      "Resource": (1220, 65, 1660, 300), "Quiz": (600, 405, 1070, 650),
      "QuizAttempt": (1210, 440, 1660, 665), "Booking": (60, 690, 530, 970)
    }
    details = {
      "User": ["_id (PK)", "name, email, password", "isTutor, hourlyRate, bio, skills"],
      "Group": ["_id (PK)", "name, inviteCode", "owner (FK User)", "members (FK User[])"],
      "Resource": ["_id (PK)", "fileName, url, fileType", "uploadedBy (FK User)", "group (FK Group)"],
      "Quiz": ["_id (PK)", "title, questions[]", "group (FK Group)", "createdBy (FK User)"],
      "QuizAttempt": ["_id (PK)", "quiz (FK Quiz)", "user (FK User)", "score, timestamps"],
      "Booking": ["_id (PK)", "tutor (FK User)", "student (FK User)", "startTime, endTime"]
    }
    for name, coords in boxes.items():
        x1, y1, x2, y2 = coords
        d.rounded_rectangle(coords, radius=12, fill="#F8FAFD", outline="#27364B", width=3)
        d.rectangle((x1, y1, x2, y1+48), fill="#E5EBF5", outline="#27364B", width=2)
        d.text((x1+14, y1+8), name, font=image_font(None, 25, True), fill="#14213D")
        y = y1+62
        for ln in details[name]:
            d.text((x1+14, y), ln, font=image_font(None, 18), fill="#263247")
            y += 30
    arrow(d, (480, 160), (620, 160))
    arrow(d, (1070, 175), (1220, 175))
    arrow(d, (850, 310), (850, 405))
    arrow(d, (1070, 530), (1210, 530))
    arrow(d, (330, 330), (360, 690))
    arrow(d, (480, 245), (600, 520))
    im.save(TMP / "er_diagram.png")

    # 3.6 flowchart
    im = Image.new("RGB", (1200, 1000), "white")
    d = ImageDraw.Draw(im)
    flow = [
      ("Start", "oval"), ("Open StudySync", "box"), ("Already signed in?", "diamond"),
      ("Login / register", "box"), ("Open dashboard", "box"), ("Create or join group", "box"),
      ("Open group room", "box"), ("Use chat, resources, quiz, whiteboard or video", "box"),
      ("End / leave room", "oval")]
    ys = [30, 125, 235, 355, 475, 595, 715, 825, 935]
    for (label, shape), y in zip(flow, ys):
        cx = 600
        if shape == "oval":
            d.ellipse((cx-165, y, cx+165, y+58), fill="#EDF5EF", outline="#27364B", width=3)
            d.text((cx-60, y+15), label, font=image_font(None, 22, True), fill="#14213D")
        elif shape == "diamond":
            pts = [(cx, y), (cx+210, y+48), (cx, y+96), (cx-210, y+48)]
            d.polygon(pts, fill="#FFF4E6", outline="#27364B")
            d.text((cx-110, y+33), label, font=image_font(None, 21, True), fill="#14213D")
        else:
            box(d, (cx-260, y, cx+260, y+62), label, fill="#EEF4FF", font_size=21)
    for y1, y2 in zip(ys[:-1], ys[1:]):
        arrow(d, (600, y1+62), (600, y2), None)
    d.text((820, 333), "No", font=image_font(None, 18, True), fill="#27364B")
    d.text((625, 459), "Yes", font=image_font(None, 18, True), fill="#27364B")
    im.save(TMP / "flowchart.png")

    # 3.7 realtime event flow
    im = Image.new("RGB", (1600, 740), "white")
    d = ImageDraw.Draw(im)
    box(d, (40, 130, 430, 560), "Client A", ["ChatBox emits message", "Whiteboard emits line", "VideoRoom requests media", "Socket.IO client"], fill="#EEF4FF")
    box(d, (610, 150, 990, 540), "Node server", ["Socket.IO connection", "Group room broadcast", "Video room peer list", "In-memory message map"], fill="#F1F7F0")
    box(d, (1170, 130, 1560, 560), "Client B", ["Receives chat history", "Draws remote line", "Discovers peer ID", "PeerJS media stream"], fill="#EEF4FF")
    arrow(d, (430, 260), (610, 260), "events")
    arrow(d, (990, 260), (1170, 260), "broadcast")
    arrow(d, (1170, 425), (990, 425), "peer joins / leaves")
    arrow(d, (430, 460), (1170, 460), "WebRTC audio/video")
    im.save(TMP / "realtime.png")

    # 3.8 validation workflow
    im = Image.new("RGB", (1400, 760), "white")
    d = ImageDraw.Draw(im)
    steps = [
      ("HTTP request", (30, 230, 260, 390)),
      ("Authentication", (330, 230, 580, 390)),
      ("Authorization", (650, 230, 900, 390)),
      ("Controller validation", (970, 230, 1220, 390))]
    for name, coords in steps:
        box(d, coords, name, fill="#EEF4FF", font_size=22)
    arrow(d, (260, 310), (330, 310))
    arrow(d, (580, 310), (650, 310))
    arrow(d, (900, 310), (970, 310))
    box(d, (510, 520, 900, 680), "Database / response", ["Read or write allowed data", "Return status and JSON"], fill="#F1F7F0")
    arrow(d, (1090, 390), (810, 520))
    box(d, (30, 520, 400, 680), "Rejected request", ["401: token missing/invalid", "403: not a group member", "4xx/5xx: request error"], fill="#FFF0F0")
    arrow(d, (455, 390), (260, 520))
    arrow(d, (775, 390), (340, 520))
    im.save(TMP / "verification.png")

    # Implementation-based UI illustrations, deliberately labeled as illustrations.
    ui_screens()


def ui_screens():
    def frame(title, subtitle, kind):
        im = Image.new("RGB", (1500, 900), "#0B1120")
        d = ImageDraw.Draw(im)
        d.rectangle((0, 0, 1500, 54), fill="#E7EAF0")
        d.ellipse((18, 18, 32, 32), fill="#EF6B63")
        d.ellipse((42, 18, 56, 32), fill="#F3C14B")
        d.ellipse((66, 18, 80, 32), fill="#57BD75")
        d.rounded_rectangle((220, 10, 1280, 44), radius=12, fill="white", outline="#D0D4DC")
        d.text((245, 17), "localhost:5173", font=image_font(None, 18), fill="#536075")
        d.rectangle((0, 54, 1500, 118), fill="#10192B")
        d.text((55, 74), "StudySync", font=image_font(None, 28, True), fill="#FFFFFF")
        d.text((960, 82), "Home     Dashboard     Tutors     Become a Tutor", font=image_font(None, 19), fill="#CBD5E1")
        d.text((70, 155), title, font=image_font(None, 38, True), fill="#FFFFFF")
        d.text((70, 210), subtitle, font=image_font(None, 22), fill="#A7B1C3")
        if kind == "home":
            d.text((70, 310), "Study together from anywhere", font=image_font(None, 50, True), fill="#FFFFFF")
            d.text((70, 385), "Create study groups, collaborate on whiteboards, join live video", font=image_font(None, 22), fill="#B7C0D0")
            d.text((70, 420), "sessions, share resources, and practice with quizzes.", font=image_font(None, 22), fill="#B7C0D0")
            for i, (label, color) in enumerate([("Study Groups", "#8B5CF6"), ("Video Rooms", "#3B82F6"), ("Resources", "#EC4899"), ("Quizzes", "#22C55E")]):
                x = 70 + (i%2)*265; y = 520 + (i//2)*145
                d.rounded_rectangle((x,y,x+235,y+115), radius=18, fill="#141F33", outline="#34415A", width=2)
                d.ellipse((x+18,y+18,x+42,y+42), fill=color)
                d.text((x+55,y+20), label, font=image_font(None, 20, True), fill="white")
                d.text((x+18,y+66), "Collaborate with your", font=image_font(None, 16), fill="#A7B1C3")
                d.text((x+18,y+87), "classmates in one place.", font=image_font(None, 16), fill="#A7B1C3")
            d.rounded_rectangle((900, 285, 1410, 780), radius=24, fill="#172235", outline="#46516A", width=2)
            d.text((955, 330), "Welcome Back", font=image_font(None, 34, True), fill="white")
            d.text((955, 390), "Login to continue your study journey", font=image_font(None, 18), fill="#B7C0D0")
            for y, label in [(465, "Email address"), (545, "Password")]:
                d.rounded_rectangle((955,y,1355,y+55), radius=12, fill="#202C40", outline="#46516A")
                d.text((980,y+16), label, font=image_font(None, 18), fill="#8492A8")
            d.rounded_rectangle((955,630,1355,690), radius=14, fill="#6D5AE6")
            d.text((1110,647), "Login", font=image_font(None, 20, True), fill="white")
        elif kind == "dashboard":
            d.rounded_rectangle((70, 300, 1430, 465), radius=22, fill="#172235", outline="#34415A", width=2)
            d.text((110,335), "Your collaborative workspace", font=image_font(None, 24, True), fill="#A98DFF")
            d.text((110,380), "Welcome to your Study Dashboard", font=image_font(None, 38, True), fill="white")
            d.rounded_rectangle((1080, 345, 1370, 410), radius=14, fill="#6654DB")
            d.text((1120, 365), "+  Create New Group", font=image_font(None, 20, True), fill="white")
            d.text((80, 520), "Join a Study Group", font=image_font(None, 28, True), fill="white")
            d.rounded_rectangle((80,570,1080,630), radius=12, fill="#162236", outline="#46516A")
            d.text((105,589), "Enter invite code...", font=image_font(None, 18), fill="#8492A8")
            d.rounded_rectangle((1110,570,1360,630), radius=12, fill="#18A36A")
            d.text((1185,589), "Join Group", font=image_font(None, 19, True), fill="white")
            d.text((80, 695), "Your Study Groups", font=image_font(None, 29, True), fill="white")
            for x, name in [(80,"Data Structures"),(535,"Web Development"),(990,"Exam Preparation")]:
                d.rounded_rectangle((x,745,x+400,845), radius=18, fill="#141F33", outline="#34415A", width=2)
                d.text((x+22,770), name, font=image_font(None, 22, True), fill="white")
                d.text((x+22,810), "Open study room  →", font=image_font(None, 17), fill="#B4C0D3")
        elif kind == "room":
            titles = [("Live Chat",(70,300,410,810)),("Collaborative Whiteboard",(430,300,1010,810)),("Shared Resources",(1030,300,1430,530)),("Quiz Zone",(1030,550,1430,810))]
            for label,(x1,y1,x2,y2) in titles:
                d.rounded_rectangle((x1,y1,x2,y2), radius=17, fill="#111B2D", outline="#35425B", width=2)
                d.text((x1+20,y1+18),label,font=image_font(None,20,True),fill="white")
            for j,msg in enumerate(["Welcome to the group!","Let's review today's topic."]):
                d.rounded_rectangle((95,360+j*68,385,410+j*68), radius=12, fill="#242F45")
                d.text((110,376+j*68),msg,font=image_font(None,15),fill="#D8DFEB")
            d.rectangle((455,350,985,755), fill="#0F172A", outline="#46516A", width=2)
            d.line((520,620,645,500,750,560,885,410), fill="#67A3FF", width=8)
            d.line((540,700,700,655,825,715), fill="#D28AFF", width=6)
            d.rounded_rectangle((1055,370,1400,425),radius=10,fill="#1D2A40",outline="#46516A")
            d.text((1075,388),"Choose a file to upload",font=image_font(None,16),fill="#B5C0D0")
            d.rounded_rectangle((1055,450,1400,500),radius=10,fill="#6654DB")
            d.text((1175,466),"Upload Resource",font=image_font(None,16,True),fill="white")
            d.rounded_rectangle((1055,620,1400,680),radius=10,fill="#1D2A40",outline="#46516A")
            d.text((1075,638),"Create quiz questions",font=image_font(None,16),fill="#B5C0D0")
        elif kind == "register":
            d.rounded_rectangle((100,285,720,790),radius=24,fill="#172235",outline="#46516A",width=2)
            d.text((155,325),"Create your account",font=image_font(None,34,True),fill="white")
            d.text((155,380),"Join your classmates on StudySync",font=image_font(None,19),fill="#A7B1C3")
            for y,label in [(450,"Full name"),(535,"Email address"),(620,"Password")]:
                d.text((160,y-26),label,font=image_font(None,17,True),fill="#D8DFEB")
                d.rounded_rectangle((155,y,665,y+52),radius=10,fill="#202C40",outline="#46516A")
            d.rounded_rectangle((155,715,665,765),radius=12,fill="#6D5AE6")
            d.text((345,729),"Create account",font=image_font(None,19,True),fill="white")
            d.rounded_rectangle((810,310,1390,750),radius=24,fill="#141F33",outline="#34415A",width=2)
            d.text((865,365),"Study together",font=image_font(None,37,True),fill="white")
            d.text((865,430),"Create groups and learn with peers.",font=image_font(None,21),fill="#B7C0D0")
            for i,(label,color) in enumerate([("Study Groups","#8B5CF6"),("Live Study Rooms","#3B82F6"),("Shared Resources","#EC4899")]):
                y=510+i*70
                d.ellipse((870,y,900,y+30),fill=color)
                d.text((925,y+2),label,font=image_font(None,20,True),fill="#E8EDF7")
        elif kind == "tutors":
            d.text((75,300),"Explore Tutors",font=image_font(None,30,True),fill="white")
            d.rounded_rectangle((75,355,1425,420),radius=18,fill="#111B2D",outline="#35425B")
            d.text((105,376),"Search tutors by name or subject...",font=image_font(None,19),fill="#8492A8")
            cards=[("Alex Morgan","Computer Science","Algorithms and programming"),("Samira Lee","Mathematics","Calculus and statistics"),("Jordan Patel","Web Development","React and JavaScript")]
            for i,(name,subject,desc) in enumerate(cards):
                x=75+i*455
                d.rounded_rectangle((x,465,x+420,810),radius=20,fill="#111B2D",outline="#35425B",width=2)
                d.ellipse((x+25,495,x+100,570),fill=["#6548C8","#2563A7","#168B76"][i])
                d.text((x+125,505),name,font=image_font(None,22,True),fill="white")
                d.text((x+125,540),subject,font=image_font(None,17),fill="#A7B1C3")
                d.text((x+25,600),desc,font=image_font(None,16),fill="#D8DFEB")
                d.text((x+25,650),"Profile details and skills",font=image_font(None,15),fill="#A7B1C3")
                d.rounded_rectangle((x+25,725,x+395,775),radius=12,fill="#315C9B")
                d.text((x+150,738),"View / book",font=image_font(None,18,True),fill="white")
        elif kind == "studytools":
            for label,rect in [("Shared Resources",(70,300,700,810)),("Quiz Practice",(745,300,1430,810))]:
                d.rounded_rectangle(rect,radius=18,fill="#111B2D",outline="#35425B",width=2)
                d.text((rect[0]+24,rect[1]+22),label,font=image_font(None,24,True),fill="white")
            d.text((105,365),"Upload a resource",font=image_font(None,19,True),fill="#D8DFEB")
            d.rounded_rectangle((105,410,655,480),radius=12,fill="#1D2A40",outline="#46516A")
            d.text((130,433),"Choose a file...",font=image_font(None,17),fill="#A7B1C3")
            d.rounded_rectangle((105,500,655,550),radius=12,fill="#6654DB")
            d.text((280,514),"Upload resource",font=image_font(None,18,True),fill="white")
            for i,name in enumerate(["Lecture notes.pdf","Week 3 slides.pptx","Practice sheet.docx"]):
                y=600+i*55
                d.rounded_rectangle((105,y,655,y+42),radius=8,fill="#19263A")
                d.text((125,y+11),name,font=image_font(None,16),fill="#D8DFEB")
            d.text((780,365),"Quiz: Topic review",font=image_font(None,20,True),fill="#D8DFEB")
            d.text((780,415),"1. Which option best describes the topic?",font=image_font(None,17),fill="#E8EDF7")
            for i,label in enumerate(["Option A","Option B","Option C"]):
                y=470+i*55
                d.rounded_rectangle((785,y,1390,y+42),radius=9,fill="#1D2A40",outline="#35425B")
                d.ellipse((805,y+12,823,y+30),outline="#A7B1C3",width=2)
                d.text((840,y+10),label,font=image_font(None,16),fill="#D8DFEB")
            d.rounded_rectangle((785,660,1390,715),radius=11,fill="#168B65")
            d.text((1010,677),"Submit answers",font=image_font(None,18,True),fill="white")
        return im
    for kind, title, subtitle in [
      ("home","Home and sign-in","Entry point, feature overview, and login form"),
      ("dashboard","Student dashboard","Create or join groups and open a study room"),
      ("room","Study group room","Chat, canvas, resources, and quiz tools"),
      ("register","Account registration","Name, email, and password fields from the registration page"),
      ("tutors","Tutor directory","Tutor search, cards, and booking entry point"),
      ("studytools","Group resources and quiz","Illustrative resource list and quiz attempt panel")]:
        frame(title, subtitle, kind).save(TMP / f"ui_{kind}.png")


def add_toc_entry(doc, label, page):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.tab_stops.add_tab_stop(Inches(6.82), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    r = p.add_run(label + "\t")
    set_run_font(r, 10.5)
    if page in {"ii", "iii", "iv", "v", "vi", "ix", "x"}:
        page_run = p.add_run(page)
        set_run_font(page_run, 10.5)
        return p
    match = re.match(r"^(\d+)\.\s", label)
    target = f"H_Chapter{match.group(1)}" if match else "H_" + slug(label)
    add_page_ref(p, target, page)
    return p


def main():
    make_diagrams()
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.5), Inches(11)
    sec.top_margin, sec.bottom_margin = Inches(0.78), Inches(0.72)
    sec.left_margin, sec.right_margin = Inches(0.9), Inches(0.9)
    sec.footer_distance = Inches(0.33)
    set_page_border(sec)
    set_page_numbering(sec, "lowerRoman", 1)
    add_page_field(sec.footer.paragraphs[0])

    # Global paragraph styles matching the supplied college report.
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.font.size = Pt(12)
    normal.paragraph_format.line_spacing = 1.32
    normal.paragraph_format.space_after = Pt(7)
    for style_name in ("Heading 1", "Heading 2", "Heading 3", "List Bullet"):
        s = doc.styles[style_name]
        s.font.name = "Times New Roman"
        s._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")

    # Cover page
    for _ in range(1):
        add_para(doc, "A", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14, before=22, after=4)
        add_para(doc, "MINOR PROJECT REPORT", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=17, after=4)
        add_para(doc, "ON", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=13, after=13)
        add_para(doc, "STUDYSYNC", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=20, after=6)
        add_para(doc, "A Collaborative Web Platform for Group Learning", align=WD_ALIGN_PARAGRAPH.CENTER, italic=True, size=13, after=19)
        add_para(doc, "Submitted to", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=12, after=7)
        add_para(doc, "[UNIVERSITY NAME]", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=15, after=20)
        add_para(doc, "In partial fulfilment of the requirements for", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, italic=True, size=12, after=10)
        add_para(doc, "[DEGREE / PROGRAMME]", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14, after=5)
        add_para(doc, "COMPUTER SCIENCE AND ENGINEERING", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14, after=15)
        add_para(doc, "By", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, after=4)
        add_para(doc, "[STUDENT NAME]", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=13, after=3)
        add_para(doc, "[ROLL NUMBER]", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, after=10)
        add_para(doc, "Under the Guidance of", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, after=4)
        add_para(doc, "[PROJECT GUIDE NAME AND DESIGNATION]", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, after=18)
        add_para(doc, "DEPARTMENT OF COMPUTER SCIENCE AND ENGINEERING", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=11, after=4)
        add_para(doc, "[COLLEGE NAME], [CITY]", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=11, after=4)
        add_para(doc, "SESSION [20XX-XX]", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=11, after=0)

    # Declaration
    doc.add_page_break()
    add_para(doc, "DECLARATION BY THE CANDIDATE", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14, after=22)
    add_body(doc, "I, [STUDENT NAME], declare that this project report titled “StudySync: A Collaborative Web Platform for Group Learning” documents the design and implementation of the StudySync project completed as part of my academic programme. The report has been prepared for submission to [COLLEGE / UNIVERSITY NAME] under the guidance of [PROJECT GUIDE NAME].")
    add_body(doc, "I have reviewed the project description, diagrams, database details, and test results presented in this report. Sources used for technical background are cited in the bibliography. I understand that this declaration should be signed only after confirming that the report accurately represents my contribution and the project work carried out by the team.")
    add_para(doc, "", after=35)
    add_para(doc, "Date: ____________________", size=11, after=18)
    add_para(doc, "Place: ___________________", size=11, after=25)
    add_para(doc, "Signature of Candidate", bold=True, size=11, after=1)

    # Guide and department certificate
    doc.add_page_break()
    add_para(doc, "CERTIFICATE", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14, after=22)
    add_body(doc, "This is to certify that the project report entitled “StudySync: A Collaborative Web Platform for Group Learning” is an account of the project work carried out by [STUDENT NAME], Roll Number [ROLL NUMBER], of [PROGRAMME / SEMESTER], under my guidance and supervision during the academic session [20XX-XX].")
    add_body(doc, "To the best of my knowledge, the work presented in this report has been completed for the stated academic requirement and is submitted for examination and evaluation. The technical descriptions and test outcomes should be read together with the implementation and limitations recorded in the report.")
    add_para(doc, "", after=46)
    add_para(doc, "[PROJECT GUIDE NAME]", align=WD_ALIGN_PARAGRAPH.LEFT, bold=True, size=11, after=2)
    add_para(doc, "Project Guide", size=11, after=24)
    add_para(doc, "Recommended and forwarded for examination:", bold=True, size=11, after=32)
    add_para(doc, "[HEAD OF DEPARTMENT NAME]", bold=True, size=11, after=2)
    add_para(doc, "Head of Department, Computer Science and Engineering", size=11, after=1)
    add_para(doc, "[COLLEGE NAME]", size=11)

    # Examiner certificate
    doc.add_page_break()
    add_para(doc, "CERTIFICATE BY THE EXAMINERS", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14, after=24)
    add_body(doc, "This is to certify that the project report entitled “StudySync: A Collaborative Web Platform for Group Learning”, submitted by [STUDENT NAME], [ROLL NUMBER], has been examined by the undersigned and is recommended for consideration toward the partial fulfilment of [DEGREE / PROGRAMME] at [UNIVERSITY NAME].")
    add_para(doc, "", after=82)
    t = doc.add_table(rows=2, cols=2)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, name in enumerate(("Internal Examiner", "External Examiner")):
        t.cell(0,i).text = "\n\nName and Signature\n\n"
        t.cell(1,i).text = name + "\nDate: __________________"
        for row in t.rows:
            for cell in row.cells:
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                for p in cell.paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in p.runs:
                        set_run_font(run, 11, bold=(row == t.rows[1]))

    # Acknowledgement
    doc.add_page_break()
    add_para(doc, "ACKNOWLEDGEMENT", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14, after=22)
    add_body(doc, "I express my sincere gratitude to [PROJECT GUIDE NAME] for guidance, feedback, and encouragement during the planning and development of StudySync. The discussions helped shape the project requirements and clarify the design of its learning and collaboration modules.")
    add_body(doc, "I thank the Head of the Department, faculty members, and staff of the Department of Computer Science and Engineering at [COLLEGE NAME] for providing academic support and the opportunity to complete this project.")
    add_body(doc, "I am grateful to my classmates and friends who shared feedback on the study-group workflow and interface. I also thank my family for their support throughout the project and report preparation.")
    add_para(doc, "[STUDENT NAME]", align=WD_ALIGN_PARAGRAPH.RIGHT, bold=True, size=11, before=24)

    # Abstract
    doc.add_page_break()
    add_para(doc, "ABSTRACT", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14, after=20)
    abstract = (
      "Students often coordinate study sessions through separate tools for messaging, file sharing, quizzes, and video calls. StudySync is a web application designed to bring common group-learning activities into one workspace. A registered user can create a study group or join one with an invite code. Inside a group room, members can exchange messages, share files, create and attempt quizzes, view quiz scores, draw on a collaborative canvas, and start a peer-to-peer audio/video session. The application also includes tutor profiles and booking endpoints.\n\n"
      "The frontend is implemented in React with Vite, React Router, Redux Toolkit, and Axios. The backend uses Node.js and Express to provide REST endpoints and Socket.IO event handlers. MongoDB stores user, group, resource, quiz, quiz-attempt, and booking documents through Mongoose. Uploaded files are sent to ImageKit, while file metadata and the returned URL are kept in MongoDB. Authentication uses bcryptjs password hashing and signed JWTs stored in HTTP-only cookies. PeerJS provides a signalling path for WebRTC media connections.\n\n"
      "This report describes the requirements, system architecture, modules, data model, interfaces, implementation, and verification status. Automated checks performed for this report include frontend linting and production build, backend syntax checks, and two authentication middleware tests. Full database-backed and multi-user integration checks require the configured database and external services to be reachable. The current prototype therefore demonstrates the principal workflows while identifying persistence, validation, scaling, and deployment work for future improvement."
    )
    for para in abstract.split("\n\n"):
        add_body(doc, para)
    add_para(doc, "Keywords: collaborative learning, study group, React, Node.js, MongoDB, Socket.IO", bold=True, size=10.5, before=8)

    # Table of contents, two pages, in the style of the example report.
    doc.add_page_break()
    add_para(doc, "TABLE OF CONTENT", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14, after=10)
    prelim_entries = [
      ("Declaration by the candidate", "ii"), ("Certificate", "iii"),
      ("Certificate by the examiners", "iv"), ("Acknowledgement", "v"),
      ("Abstract", "vi"), ("List of Tables", "ix"), ("List of Figures", "x"),
      ("1. Introduction", "1"), ("1.1 Overview", "1"),
      ("1.2 Background and Motivation", "1"), ("1.3 Review of Related Work", "2"),
      ("1.4 Problem Statement", "2"), ("1.5 Objective of the Project", "3"),
      ("1.6 Scope of the Project", "3")]
    toc_paras = []
    for label, page in prelim_entries:
        toc_paras.append(add_toc_entry(doc, label, page))
    doc.add_page_break()
    add_para(doc, "TABLE OF CONTENT (CONTINUED)", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=13, after=10)
    rest_entries = [
      ("1.7 Existing System and Proposed System", "3"), ("1.8 Feasibility Study", "4"),
      ("1.9 Development Methodology", "4"), ("1.10 Organisation of the Report", "4"),
      ("2. System Requirement", "6"), ("2.1 Hardware Requirement", "6"),
      ("2.2 Software Requirement", "6"), ("2.3 User Classes and Characteristics", "7"),
      ("2.4 Functional Requirement", "7"), ("2.5 Non-functional Requirement", "8"),
      ("2.6 Constraints and Assumptions", "8"), ("2.7 Risk Analysis", "9"),
      ("3. System Design", "10"), ("3.1 System Architecture", "10"),
      ("3.2 Module Description", "11"), ("3.3 Use case Diagram", "11"),
      ("3.4 Data flow diagram", "13"), ("3.5 ER Diagram", "14"),
      ("3.6 Flowchart", "15"), ("3.7 Interface Design", "17"),
      ("3.8 Verification Workflow Design", "17"), ("4. Implementation", "19"),
      ("4.1 Front-end Technologies", "19"), ("4.2 Back-end Technologies", "21"),
      ("4.3 Database Design", "22"), ("4.4 Screenshots of the project", "26"),
      ("4.5 Testing", "27"), ("5. Conclusion and Future Scope", "29"),
      ("5.1 Conclusion", "29"), ("5.2 Limitations", "29"),
      ("5.3 Future Enhancement", "29"), ("5.4 Application of the Project", "30"),
      ("5.5 Social Impact and Sustainability", "30"),
      ("6. Reference and Bibliography", "31")]
    for label, page in rest_entries:
        toc_paras.append(add_toc_entry(doc, label, page))

    # Table list
    doc.add_page_break()
    add_para(doc, "LIST OF TABLES", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14, after=9)
    table_entries = [
      ("1.1", "Comparison of existing and proposed systems", "3"),
      ("2.1", "Hardware requirement", "6"), ("2.2", "Software requirement", "6"),
      ("2.3", "Functional requirements", "7"), ("2.4", "Risk analysis and mitigation", "9"),
      ("3.1", "Main use cases", "12"), ("4.1", "Frontend routes", "19"),
      ("4.2", "Backend API routes", "21"), ("4.3", "User collection", "23"),
      ("4.4", "Group collection", "23"), ("4.5", "Resource collection", "23"),
      ("4.6", "Quiz and quiz-attempt collections", "24"),
      ("4.7", "Booking collection", "24"), ("4.8", "Test and verification results", "27")]
    table_index = add_table(doc, "Table No.     Table Name     Page No.", ["Table No.", "Table Name", "Page No."], table_entries,
              [0.9, 5.0, 0.9], 9.5)
    table_targets = [
      "T_" + slug("Table 1.1 Comparison of existing and proposed systems"),
      "T_" + slug("Table 2.1 Hardware requirement"),
      "T_" + slug("Table 2.2 Software requirement"),
      "T_" + slug("Table 2.3 Functional requirements"),
      "T_" + slug("Table 2.4 Risk analysis and mitigation"),
      "T_" + slug("Table 3.1 Main use cases"),
      "T_" + slug("Table 4.1 Frontend routes"),
      "T_" + slug("Table 4.2 Backend API routes"),
      "T_" + slug("Table 4.3 Structure of users"),
      "T_" + slug("Table 4.4 Structure of groups"),
      "T_" + slug("Table 4.5 Structure of resources"),
      "T_" + slug("Table 4.6 Structure of quizzes and attempts"),
      "T_" + slug("Table 4.7 Structure of bookings"),
      "T_" + slug("Table 4.8 Test and verification results")]
    for i, item in enumerate(table_entries):
        set_cell_page_ref(table_index.rows[i+1].cells[2], table_targets[i], item[2])

    # Figure list
    doc.add_page_break()
    add_para(doc, "LIST OF FIGURES", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14, after=9)
    fig_entries = [
      ("3.1", "System architecture", "10"), ("3.2", "Use case diagram", "12"),
      ("3.3", "Data flow diagram, Level 0", "13"), ("3.4", "Data flow diagram, Level 1", "14"),
      ("3.5", "Entity relationship diagram", "15"), ("3.6", "Flowchart of user activity", "16"),
      ("3.7", "Real-time collaboration event flow", "17"),
      ("3.8", "Verification workflow", "18"), ("4.1", "Home and sign-in interface preview", "26"),
      ("4.2", "Dashboard interface preview", "26"), ("4.3", "Group-room interface preview", "27")]
    figure_index = add_table(doc, "Figure No.     Figure Name     Page No.", ["Figure No.", "Figure Name", "Page No."], fig_entries,
              [0.9, 5.0, 0.9], 9.5)
    figure_targets = [
      "F_" + slug("Figure 3.1 System architecture"),
      "F_" + slug("Figure 3.2 Use case diagram"),
      "F_" + slug("Figure 3.3 Data flow diagram, Level 0"),
      "F_" + slug("Figure 3.4 Data flow diagram, Level 1"),
      "F_" + slug("Figure 3.5 Entity relationship diagram"),
      "F_" + slug("Figure 3.6 Flowchart of user activity"),
      "F_" + slug("Figure 3.7 Real-time collaboration event flow"),
      "F_" + slug("Figure 3.8 Verification workflow"),
      "F_" + slug("Figure 4.1 Home and sign-in interface preview (illustration)"),
      "F_" + slug("Figure 4.2 Student dashboard interface preview (illustration)"),
      "F_" + slug("Figure 4.3 Study group room interface preview (illustration)")]
    for i, item in enumerate(fig_entries):
        set_cell_page_ref(figure_index.rows[i+1].cells[2], figure_targets[i], item[2])

    # Main text begins with Arabic numbering.
    main_sec = doc.add_section(WD_SECTION.NEW_PAGE)
    main_sec.page_width, main_sec.page_height = Inches(8.5), Inches(11)
    main_sec.top_margin, main_sec.bottom_margin = Inches(0.78), Inches(0.72)
    main_sec.left_margin, main_sec.right_margin = Inches(0.9), Inches(0.9)
    main_sec.footer_distance = Inches(0.33)
    main_sec.footer.is_linked_to_previous = False
    set_page_border(main_sec)
    set_page_numbering(main_sec, "decimal", 1)
    add_page_field(main_sec.footer.paragraphs[0])

    # CHAPTER 1
    add_chapter(doc, 1, "Introduction")
    add_heading(doc, "1.1 Overview")
    add_body(doc, "StudySync is a web-based collaborative learning platform that combines group study tools in one application. A learner can create a study group or join one through an invite code. The group room provides a live chat area, shared whiteboard, resource upload and list, quiz creation and participation, leaderboard, and video room.")
    add_body(doc, "The project follows a client-server design. The React frontend presents the user interface and manages client-side state. The Express backend provides HTTP APIs and Socket.IO event handlers. MongoDB stores application records, while ImageKit stores uploaded file content. PeerJS supplies a signalling server for browser-to-browser WebRTC calls.")
    add_body(doc, "StudySync also includes tutor profile and booking features. Users can mark themselves as tutors by entering skills, a short bio, and an hourly rate. Other users can view tutors and request a time slot. The project is a prototype: several workflows are represented in the code, while complete database-backed integration and production deployment need further verification.")

    add_heading(doc, "1.2 Background and Motivation")
    add_body(doc, "Students commonly use one application for class communication, another for sharing notes, a separate quiz website for practice, and a video meeting tool for live discussion. Moving between these tools can interrupt a study session, split group context, and make it harder to connect a resource with the topic being discussed.")
    add_body(doc, "StudySync is motivated by the need for a shared, group-centred study space. Its group room places conversation, learning material, quizzes, and collaboration controls together. The project also explores how real-time web technologies can support joint activities such as drawing on a canvas and joining an audio/video session.")
    add_bullet(doc, "Centralisation: keep group learning activities under a study-group workspace.")
    add_bullet(doc, "Participation: let members share materials and contribute questions.")
    add_bullet(doc, "Feedback: give learners immediate quiz scores and a group leaderboard.")
    add_bullet(doc, "Access: use browser-based tools that do not require a separate native application.")

    add_heading(doc, "1.3 Review of Related Work")
    add_body(doc, "Learning management systems provide organised courses, assignments, and assessment workflows. Their course-oriented structure can be useful for formal instruction, while StudySync focuses on small peer groups and collaborative study sessions. StudySync is not intended to replace a full learning management system or an institutional record system.")
    add_body(doc, "Messaging and video-conferencing tools support discussion, but a discussion thread may not be connected to the group’s quizzes, shared files, or study notes. Collaborative whiteboards support visual explanation, while quiz platforms support assessment. StudySync combines a limited version of these functions in a single group context.")
    add_body(doc, "The technical design uses established web patterns: React components build the interface [1], Express middleware and routes process HTTP requests [5], Mongoose models map application data to MongoDB documents [7], and Socket.IO rooms broadcast events to a selected group [8]. PeerJS wraps WebRTC connections and uses a peer server for signalling [9]. These technologies provide the building blocks; the quality of the application still depends on validation, security, testing, and reliable operations.")

    add_heading(doc, "1.4 Problem Statement")
    add_body(doc, "Students need a simple way to organise a study group and conduct common collaborative learning activities together. When chat, study material, quizzes, drawing, and video sessions are spread across separate tools, the group’s learning context becomes fragmented. The project problem is to design and implement a browser-based application that places these activities inside a shared study-group workflow while applying authentication and group membership checks to protected operations.")

    add_heading(doc, "1.5 Objective of the Project")
    for text in [
      "To develop a browser-based platform for creating and joining study groups.",
      "To implement registration, login, logout, and protected API access.",
      "To provide group chat and a collaborative whiteboard using real-time events.",
      "To allow group members to upload resources and retrieve group resource lists.",
      "To support quiz creation, answer submission, score calculation, and leaderboards.",
      "To provide video-room and tutor-profile / booking workflows as part of the prototype.",
      "To document the architecture, data model, implementation, and verification status accurately."]:
        add_bullet(doc, text)

    add_heading(doc, "1.6 Scope of the Project")
    add_body(doc, "The scope includes the React user interface, Express API, MongoDB schemas, JWT-based authentication, group membership operations, file upload integration, quizzes, quiz attempts, tutor records, booking records, chat events, whiteboard events, and PeerJS video signalling. The user interface includes Home, Register, Login, Dashboard, GroupRoom, Tutors, and BecomeTutor pages.")
    add_body(doc, "The project does not currently provide a full course-authoring system, institutional single sign-on, role-based administration, persistent chat storage, audit logs, payment processing for tutor sessions, or a guaranteed multi-server real-time deployment. These items are outside the present implementation scope and are discussed as limitations or future enhancements.")

    add_heading(doc, "1.7 Existing System and Proposed System")
    add_body(doc, "In an existing study workflow, students may use chat, file storage, online quiz tools, whiteboards, and video applications separately. StudySync proposes a single study-group interface where these activities are colocated. It does not provide every advanced feature of the separate products; the comparison below describes the intended project value and current prototype scope.")
    add_table(doc, "Table 1.1 Comparison of existing and proposed systems",
      ["Feature", "Separate tools", "StudySync prototype"], [
        ("Group membership", "May be managed across services", "Create group or join by invite code"),
        ("Conversation", "Chat application", "Socket.IO group chat"),
        ("Shared learning material", "External file link or drive", "Upload and list files in a group"),
        ("Collaborative explanation", "Separate whiteboard tool", "Shared canvas drawing events"),
        ("Practice and feedback", "Separate quiz service", "Group quizzes, score, leaderboard"),
        ("Live discussion", "Separate meeting link", "PeerJS/WebRTC video-room workflow"),
        ("Persistence", "Depends on selected tool", "MongoDB for core records; chat memory is temporary")],
      [1.45, 2.55, 2.8], 9)

    add_heading(doc, "1.8 Feasibility Study")
    add_heading(doc, "Technical Feasibility", level=3)
    add_body(doc, "The stack uses established JavaScript technologies and available packages. React and Redux Toolkit support component-based interface and state management. Node.js and Express provide the server runtime and REST routes. MongoDB and Mongoose support document-oriented records. Socket.IO supports room broadcasts, while PeerJS simplifies WebRTC peer setup. ImageKit is used as an external file service. Technical feasibility depends on valid environment configuration, reachable MongoDB and ImageKit credentials, correct CORS origins, and browser permission for camera and microphone.")
    add_heading(doc, "Operational Feasibility", level=3)
    add_body(doc, "The main learner workflow is browser-based: register or log in, open the dashboard, create or join a group, then use group tools. The interface is divided into pages and components. User adoption would require clear onboarding, a working deployment, understandable error messages, and documented rules for group membership and shared content.")
    add_heading(doc, "Economic and Schedule Feasibility", level=3)
    add_body(doc, "The project can be developed with open-source libraries and a modest development computer. Cloud database, media storage, and hosting may incur costs depending on traffic and plan limits. A student project can be built incrementally: authentication and groups first, then resources and quizzes, followed by real-time tools, tutor workflows, integration, and final verification.")

    add_heading(doc, "1.9 Development Methodology")
    add_body(doc, "An incremental development approach is suitable for StudySync because each feature can be developed as a small vertical slice. A typical cycle is to define a user task, update the interface and API, connect the relevant model or event handler, and run a focused check. Integration is performed after the individual modules are available.")
    add_bullet(doc, "Requirements: identify user actions and access rules.")
    add_bullet(doc, "Design: plan routes, components, data models, and real-time event flows.")
    add_bullet(doc, "Implementation: develop frontend pages, API controllers, and socket handlers.")
    add_bullet(doc, "Verification: run lint, build, syntax, and automated middleware tests; perform integration tests when dependencies are available.")
    add_bullet(doc, "Review: record limitations and improve the next iteration.")

    add_heading(doc, "1.10 Organisation of the Report")
    add_body(doc, "Chapter 1 introduces StudySync and explains its motivation, scope, feasibility, and development approach. Chapter 2 defines the hardware and software environment, users, system requirements, assumptions, and risks. Chapter 3 presents the architecture, modules, use cases, data flows, database relationships, user flow, and access verification workflow. Chapter 4 explains frontend and backend implementation, database collections, interface previews, and testing. Chapter 5 summarises the outcome, limitations, and future enhancements. Chapter 6 provides the references and bibliography.")

    # CHAPTER 2
    add_chapter(doc, 2, "System Requirement")
    add_heading(doc, "2.1 Hardware Requirement")
    add_body(doc, "The following configuration is adequate for development and local testing. Actual requirements vary with the number of open browser tabs, local build tools, and whether video calling is used.")
    add_table(doc, "Table 2.1 Hardware requirement", ["Component", "Suggested configuration"], [
      ("Processor", "Intel Core i3 / AMD Ryzen 3 or equivalent, or higher"),
      ("Memory", "8 GB RAM recommended; 4 GB minimum for basic editing"),
      ("Storage", "At least 10 GB free for source, dependencies, and build output"),
      ("Display", "1366 × 768 or higher"),
      ("Network", "Internet access for database, media service, and peer signalling"),
      ("Peripherals", "Camera and microphone for the video-room feature")], [1.6, 5.2], 9.5)
    add_body(doc, "A user needs a recent browser and a network connection. Camera and microphone are needed only for the video feature. The browser must grant media permissions and the site should use HTTPS outside localhost for dependable secure-context behavior.", first=False)

    add_heading(doc, "2.2 Software Requirement")
    add_table(doc, "Table 2.2 Software requirement", ["Software / library", "Purpose in StudySync"], [
      ("Windows, Linux, or macOS", "Development operating system"),
      ("Node.js and npm", "Run frontend tooling and backend server"),
      ("React and Vite", "Build and serve the frontend interface"),
      ("React Router", "Client-side page routing"),
      ("Redux Toolkit", "Shared application state and async requests"),
      ("Axios", "HTTP client for backend API calls"),
      ("Node.js and Express", "Backend runtime, middleware, and REST APIs"),
      ("MongoDB and Mongoose", "Persistent document database and schemas"),
      ("Socket.IO", "Real-time chat and collaboration events"),
      ("PeerJS and WebRTC", "Peer discovery/signalling and media streams"),
      ("ImageKit", "Hosted file storage and file URLs"),
      ("Git and a modern browser", "Version control and manual review")], [2.1, 4.7], 9)
    add_body(doc, "The frontend and backend use JavaScript modules. The deployment must configure the frontend API URL, backend client origin, MongoDB URI, JWT secret, and ImageKit credentials through environment variables. Secrets must not be committed to source control.", first=False)

    add_heading(doc, "2.3 User Classes and Characteristics")
    add_table(doc, "User classes", ["User class", "Main activities", "Access characteristics"], [
      ("Student / learner", "Register, join groups, upload files, chat, use whiteboard, take quizzes", "Authenticated user; group membership needed for group resources"),
      ("Group owner", "Create a study group and invite other learners", "Owner is recorded on the group; current API does not expose a separate admin role"),
      ("Tutor", "Maintain tutor profile and be listed for discovery", "A user can set isTutor, skills, bio, and hourly rate"),
      ("Student booking a tutor", "Request a tutor time slot and view bookings", "Authenticated user; booking records reference tutor and student"),
      ("Visitor", "View the landing page and access login/register flows", "Protected pages require a user session")], [1.4, 3.2, 2.2], 8.8)

    add_heading(doc, "2.4 Functional Requirement")
    add_body(doc, "Functional requirements describe actions the implemented system is expected to support. The requirements below reflect the present source code and avoid implying that a workflow has been fully verified in a live deployment.")
    add_table(doc, "Table 2.3 Functional requirements", ["ID", "Requirement", "Main actor"], [
      ("FR-01", "Register an account with name, email, and password.", "Student"),
      ("FR-02", "Log in, receive an authentication cookie, and log out.", "Student / tutor"),
      ("FR-03", "Create a group and generate an invite code.", "Group owner"),
      ("FR-04", "Join a group using its invite code and list own groups.", "Student"),
      ("FR-05", "Open a protected group room and use group chat.", "Group member"),
      ("FR-06", "Draw and clear marks on a shared whiteboard.", "Group member"),
      ("FR-07", "Upload a file to the media service and list group resources.", "Group member"),
      ("FR-08", "Create a quiz, submit answers, and receive a score.", "Group member"),
      ("FR-09", "View quiz attempts in a leaderboard.", "Group member"),
      ("FR-10", "Join a video room and connect with peer participants.", "Group member"),
      ("FR-11", "Create a tutor profile and retrieve tutor listings.", "Tutor"),
      ("FR-12", "Create a booking and retrieve bookings involving the current user.", "Student / tutor")], [0.65, 4.6, 1.55], 8.8)

    add_heading(doc, "2.5 Non-functional Requirement")
    add_heading(doc, "Usability", level=3)
    add_body(doc, "Page labels and actions should be understandable without training. The dashboard should make group creation and joining visible. The group room should keep its tools accessible on desktop and narrower screens, with clear empty and error states.")
    add_heading(doc, "Performance", level=3)
    add_body(doc, "The interface should avoid unnecessary full-page reloads and keep requests focused. Large file uploads and video streams depend on network capacity. The current prototype has no pagination or explicit upload-size policy, so both should be addressed before handling large user volumes.")
    add_heading(doc, "Security", level=3)
    add_body(doc, "Passwords are hashed with bcryptjs. Authentication uses a signed JWT in an HTTP-only cookie. Protected API routes verify that token. Group-resource operations check membership. Production deployment should use HTTPS, strong secrets, strict CORS configuration, input validation, rate limiting, file limits, and safe error responses. A future review should also add role-specific authorization and socket authentication.")
    add_heading(doc, "Reliability and Maintainability", level=3)
    add_body(doc, "The code is divided into frontend pages, reusable components, Redux slices, backend routes, controllers, models, middleware, and socket handlers. External MongoDB, ImageKit, and peer signalling availability can affect features. Automated tests currently cover authentication middleware only; end-to-end and multi-user test coverage remains necessary.")

    add_heading(doc, "2.6 Constraints and Assumptions")
    for text in [
      "Users have an internet connection and a modern browser; video calls require camera and microphone permission.",
      "MongoDB, ImageKit, and the PeerJS signalling endpoint are configured and reachable in the deployment environment.",
      "The frontend API base URL and allowed client origin match the actual deployment domains.",
      "Group invite codes are shared only with intended participants; membership controls are enforced by API handlers for sensitive resource actions.",
      "Chat history is held in server memory and is not durable across a backend restart.",
      "The current source contains a prototype implementation; high-traffic scaling, service monitoring, and formal backup procedures are outside the present scope."]:
        add_bullet(doc, text)

    add_heading(doc, "2.7 Risk Analysis")
    add_table(doc, "Table 2.4 Risk analysis and mitigation", ["Risk", "Possible effect", "Mitigation / follow-up"], [
      ("Database DNS or network failure", "API operations fail and server may exit after connection failure", "Verify URI, DNS, network access, allow-list, and add explicit readiness/health handling"),
      ("Misconfigured frontend origin", "Browser blocks credentialed requests or Socket.IO connection", "Set and test exact allowed origins in deployment configuration"),
      ("Temporary chat storage", "Messages disappear after process restart", "Persist messages to MongoDB and define retention rules"),
      ("Unrestricted or large upload", "Storage cost, slow requests, or harmful files", "Add size/type validation, rate limits, and safe upload policy"),
      ("Invalid quiz or booking input", "Incorrect scores or conflicting bookings", "Validate fields and dates; add integration tests and atomic conflict handling"),
      ("Unauthorized socket room access", "Non-members may receive real-time data if they join a room", "Authenticate sockets and validate group membership before joining/broadcasting"),
      ("Camera permission / peer failure", "Video room cannot start or connect", "Display actionable errors and test HTTPS, signalling, and ICE paths"),
      ("External media service unavailable", "Resource upload or retrieval is disrupted", "Surface clear errors and track service availability")], [1.65, 2.1, 3.05], 8.2)

    # CHAPTER 3
    add_chapter(doc, 3, "System Design")
    add_heading(doc, "3.1 System Architecture")
    add_body(doc, "StudySync follows a layered client-server architecture. The presentation layer is the React frontend. It uses React Router to select pages, Redux Toolkit to hold shared state, and Axios to call the backend. The application layer is an Express server running on Node.js. Controllers implement operations such as authentication, group management, quiz scoring, resource handling, and bookings.")
    add_body(doc, "The same HTTP server hosts Socket.IO and a PeerJS server. Socket.IO sends group chat and whiteboard events and shares video-room peer identifiers. PeerJS uses signalling to establish peer-to-peer WebRTC media connections. MongoDB stores structured application records. ImageKit stores uploaded file content; MongoDB stores its name, MIME type, URL, uploader, and group reference.")
    add_figure(doc, "3.1", "System architecture", TMP / "architecture.png")

    add_heading(doc, "3.2 Module Description")
    add_heading(doc, "Authentication Module", level=3)
    add_body(doc, "The authentication routes support registration, login, and logout. Registration hashes the password with bcryptjs and creates a user. Login compares the submitted password with the stored hash and signs a JWT. The token is placed in an HTTP-only cookie. The `protect` middleware verifies the token and attaches the user identifier to protected requests.")
    add_heading(doc, "Group Management Module", level=3)
    add_body(doc, "The group module creates groups, generates invite codes, lets members join, lists a user’s groups, and returns a group view after checking membership. Group documents reference an owner and an array of member user IDs.")
    add_heading(doc, "Resources Module", level=3)
    add_body(doc, "The resource module accepts multipart file uploads through Multer memory storage. It checks group membership, sends the file to ImageKit, and records metadata in MongoDB. Members can retrieve the resources associated with a group.")
    add_heading(doc, "Quiz Module", level=3)
    add_body(doc, "The quiz module creates quizzes with question, option, and correct-answer data. A learner submits an answer array. The backend compares each answer with the stored answer key and records a score in a quiz-attempt document. The leaderboard sorts attempts by score and includes the user’s name.")
    add_heading(doc, "Real-time Collaboration Module", level=3)
    add_body(doc, "Socket.IO handlers support group chat, whiteboard drawing and clearing, and video-room peer announcements. Chat history is retained in an in-memory map for the active backend process. PeerJS and WebRTC handle audio/video streaming after peers discover one another.")
    add_heading(doc, "Tutor and Booking Module", level=3)
    add_body(doc, "A user can set tutor fields such as skills, bio, and hourly rate. The tutor endpoint lists users marked as tutors. Booking endpoints create a booking and retrieve bookings involving the authenticated user. A production version should strengthen validation and booking conflict handling.")

    add_heading(doc, "3.3 Use case Diagram")
    add_body(doc, "The main actors are a student and a tutor. A tutor is also an authenticated user and may use study-group functions. A student can register, sign in, manage groups, share resources, participate in quizzes, and use real-time collaboration. A tutor can maintain a tutor profile and take part in booking workflows.")
    # Use case diagram with actors and a list of supported actions as an accessible figure.
    add_table(doc, "Table 3.1 Main use cases", ["Use case", "Actor", "Result"], [
      ("Register / sign in", "Student or tutor", "Account created or session established"),
      ("Create / join group", "Student or tutor", "Group membership created or retrieved"),
      ("Share resource", "Group member", "File metadata saved for a group"),
      ("Create / attempt quiz", "Group member", "Quiz or scored attempt stored"),
      ("Chat / draw / join video", "Group member", "Real-time group event or peer connection"),
      ("Maintain tutor profile", "Tutor", "Tutor fields updated on user record"),
      ("Book tutor", "Student", "Booking record created if no overlap is found")], [2.0, 1.4, 3.4], 9)
    add_figure(doc, "3.2", "Use case diagram", TMP / "usecase.png")
    add_body(doc, "The use cases are protected by authentication where their routes use the `protect` middleware. Group membership is checked for the resource operations and group detail retrieval. Socket-level authentication and membership enforcement should be added before production deployment.", first=False)

    add_heading(doc, "3.4 Data flow diagram")
    add_body(doc, "At Level 0, the StudySync application accepts account, study, and booking actions from students and tutors. It reads and writes MongoDB records, sends uploaded files to ImageKit, and exchanges real-time events through Socket.IO. Video media flows between peer browsers through WebRTC after signalling.")
    add_figure(doc, "3.3", "Data flow diagram, Level 0", TMP / "dfd_context.png")
    add_body(doc, "The Level 1 view divides the system into authentication, group management, study tools, and tutor/booking processes. Each process reads or writes the collections it needs. File bytes are external to MongoDB, while the resource document stores the file URL and metadata.", first=False)
    add_figure(doc, "3.4", "Data flow diagram, Level 1", TMP / "dfd_level1.png")

    add_heading(doc, "3.5 ER Diagram")
    add_body(doc, "The data model uses MongoDB document collections connected through ObjectId references. User is the central entity. A group has one owner and multiple member references. A resource points to the group and uploader. A quiz points to its group and creator; quiz attempts point to the quiz and user. A booking points to two user records: tutor and student.")
    add_body(doc, "Questions are embedded as an array inside a quiz document. This makes each quiz and its question set retrievable as one document. The current model does not store individual answers in the attempt; it stores the final score and references. The diagram shows logical relationships rather than SQL foreign-key constraints.", first=False)
    add_figure(doc, "3.5", "Entity relationship diagram", TMP / "er_diagram.png")

    add_heading(doc, "3.6 Flowchart")
    add_body(doc, "A common user flow begins at the home page. An unauthenticated user registers or logs in; an authenticated user opens the dashboard. The user creates a group or joins by invite code, then opens the group room and selects a study tool. Each protected HTTP workflow sends the authentication cookie with its API request.")
    add_figure(doc, "3.6", "Flowchart of user activity", TMP / "flowchart.png")

    add_heading(doc, "3.7 Interface Design")
    add_body(doc, "The user interface uses a dark visual theme with high-contrast text and colored feature accents. The navigation bar links to the main pages. The home page introduces the platform and offers login and registration paths. The dashboard provides group creation, invite-code joining, and a list of the user’s groups. The group room places chat, whiteboard, resources, quizzes, and video controls in one responsive layout.")
    add_body(doc, "Tutor-related pages provide a tutor directory, search input, tutor cards, booking modal, and a tutor profile form. Reusable components such as GroupCard, ResourceCard, QuizCard, ChatBox, Whiteboard, and VideoRoom keep page-level code organised. On narrower displays, the group room stacks its panels vertically; wide displays use multiple columns.")
    add_figure(doc, "3.7", "Real-time collaboration event flow", TMP / "realtime.png")

    add_heading(doc, "3.8 Verification Workflow Design")
    add_body(doc, "The project’s verification workflow is an access and request-processing workflow, not a moderator approval pipeline. A protected HTTP request first passes through authentication middleware. The route/controller then checks the requested data and, for group resource operations, confirms group membership. Valid requests proceed to a database or media-service operation; invalid requests receive an appropriate HTTP response.")
    add_body(doc, "The login flow verifies the password hash before issuing a token. Quiz scoring is performed on the server so that the submitted answer array is compared with the answer key held in the quiz document. The current code still needs broader server-side validation, and Socket.IO room handlers should independently verify identity and group membership.", first=False)
    add_figure(doc, "3.8", "Verification workflow", TMP / "verification.png")

    # CHAPTER 4
    add_chapter(doc, 4, "Implementation")
    add_heading(doc, "4.1 Front-end Technologies")
    add_heading(doc, "React and JSX", level=3)
    add_body(doc, "React is used to build the interface from reusable components. JSX keeps the page structure close to the JavaScript that controls its state. Components such as ResourceList and QuizList render arrays of data, while local state handles temporary UI values such as selected quiz, invite code, and form fields [1].")
    add_heading(doc, "React Router", level=3)
    add_body(doc, "React Router maps URLs to pages without reloading the entire application [2]. The project defines routes for the landing page, dashboard, login, registration, group room, tutor directory, and tutor profile form. Dashboard, group, tutors, and tutor profile routes are wrapped with a protected-route component.")
    add_heading(doc, "Redux Toolkit and Axios", level=3)
    add_body(doc, "Redux Toolkit stores authentication, groups, resources, quizzes, and booking state [3]. Async thunks call the backend through a shared Axios instance. The Axios instance includes credentials so browser cookies can accompany requests. The API base URL is configurable through `VITE_API_URL`.")
    add_heading(doc, "Vite and CSS", level=3)
    add_body(doc, "Vite provides the development server and production bundling workflow [11]. The interface uses CSS and Tailwind utilities, including the Tailwind Vite plugin. Component-level styles control responsive layouts, borders, colors, spacing, and interaction states.")
    add_table(doc, "Table 4.1 Frontend routes", ["Path", "Page / purpose"], [
      ("/", "Home and login entry"), ("/login", "Login form"), ("/register", "Registration form"),
      ("/dashboard", "Protected group dashboard"), ("/group/:id", "Protected group workspace"),
      ("/tutors", "Protected tutor directory"), ("/become-tutor", "Protected tutor profile form")], [1.8, 5.0], 9.3)

    add_heading(doc, "4.2 Back-end Technologies")
    add_body(doc, "Node.js runs the backend JavaScript [4]. Express mounts route modules and middleware for CORS, JSON parsing, cookies, and request logging. Controllers implement the business operations. Mongoose models define MongoDB document structures and queries. The server also creates a Socket.IO instance and mounts a PeerJS server endpoint.")
    add_body(doc, "Authentication uses bcryptjs to hash passwords and jsonwebtoken to issue and verify signed tokens, following the JWT token format [10]. Multer memory storage receives uploaded files, and the ImageKit SDK forwards them to remote storage [12]. Environment configuration is loaded from a backend `.env` file; secrets and connection strings should remain outside the source repository.")
    add_table(doc, "Table 4.2 Backend API routes", ["Method", "Endpoint", "Purpose"], [
      ("POST", "/api/auth/register", "Create an account"),
      ("POST", "/api/auth/login", "Verify credentials and set JWT cookie"),
      ("POST", "/api/auth/logout", "Clear the authentication cookie"),
      ("POST / GET", "/api/groups", "Create a group / list current user groups"),
      ("POST", "/api/groups/join/:inviteCode", "Join a group by invite code"),
      ("GET", "/api/groups/:id", "Read group details after membership check"),
      ("POST / GET", "/api/resources", "Upload a resource / list by group ID"),
      ("POST", "/api/quizzes", "Create quiz"),
      ("GET", "/api/quizzes/group/:groupId", "List quizzes for a group"),
      ("POST", "/api/quizzes/submit/:quizId", "Score and save an attempt"),
      ("GET", "/api/quizzes/leaderboard/:quizId", "List quiz attempts by score"),
      ("GET / PATCH", "/api/users/tutors; /api/users/tutor-profile", "List tutors / update own tutor profile"),
      ("POST / GET", "/api/bookings", "Create booking / list current user bookings")], [1.1, 3.2, 2.5], 8.2)
    add_body(doc, "Socket.IO events include `join_group`, `leave_group`, `send_message`, `receive_message`, `chat_history`, `draw`, and `clear_board`. Video room events include `join_video_room`, `leave_video_room`, `video_room_users`, `user_connected`, and `user_disconnected`. These event names define the real-time client/server contract.", first=False)

    add_heading(doc, "4.3 Database Design")
    add_body(doc, "MongoDB stores records as documents [6]. Mongoose schemas define the fields and references used by the backend [7]. The following tables summarise the source model fields. They describe the current implementation, not an idealised relational database design.")
    add_table(doc, "Table 4.3 Structure of users", ["Field", "Type / description"], [
      ("_id", "ObjectId; document identifier"), ("name", "String"), ("email", "String; unique"),
      ("password", "String; bcrypt hash"), ("isTutor", "Boolean; defaults to false"),
      ("hourlyRate", "Number; defaults to 0"), ("bio", "String; defaults to empty"),
      ("skills", "Array of strings"), ("createdAt / updatedAt", "Timestamps")], [2.0, 4.8], 9)
    add_table(doc, "Table 4.4 Structure of groups", ["Field", "Type / description"], [
      ("_id", "ObjectId; document identifier"), ("name", "String"),
      ("owner", "ObjectId reference to User; required"),
      ("members", "Array of ObjectId references to User"),
      ("inviteCode", "Unique string generated on first save"), ("createdAt / updatedAt", "Timestamps")], [2.0, 4.8], 9)
    add_table(doc, "Table 4.5 Structure of resources", ["Field", "Type / description"], [
      ("_id", "ObjectId"), ("fileName", "String"), ("url", "ImageKit URL"),
      ("fileType", "String MIME type"), ("uploadedBy", "ObjectId reference to User"),
      ("group", "ObjectId reference to Group"), ("createdAt / updatedAt", "Timestamps")], [2.0, 4.8], 9)
    add_table(doc, "Table 4.6 Structure of quizzes and attempts", ["Collection", "Important fields"], [
      ("Quiz", "_id, title, group reference, createdBy reference, questions array"),
      ("Question subdocument", "question string, options string array, correctAnswer string"),
      ("QuizAttempt", "_id, quiz reference, user reference, score, timestamps")], [1.8, 5.0], 9)
    add_table(doc, "Table 4.7 Structure of bookings", ["Field", "Type / description"], [
      ("_id", "ObjectId"), ("tutor", "ObjectId reference to User; required"),
      ("student", "ObjectId reference to User; required"),
      ("startTime / endTime", "Date values"), ("createdAt / updatedAt", "Timestamps")], [2.0, 4.8], 9)
    add_body(doc, "References between collections are represented by ObjectIds and populated where the API needs selected user details. The quiz question list is embedded. Chat messages are not a MongoDB collection in the current code; the Socket.IO chat handler keeps recent messages in a process-local Map.")

    add_heading(doc, "4.4 Screenshots of the project")
    add_body(doc, "The following interface previews are reconstructed from the React components and project styling. They are explanatory illustrations, not screenshots captured from a running authenticated deployment. Replace them with live browser screenshots from the final environment before formal submission.")
    add_figure(doc, "4.1", "Home and sign-in interface preview (illustration)", TMP / "ui_home.png", width=6.4)
    add_figure(doc, "4.2", "Student dashboard interface preview (illustration)", TMP / "ui_dashboard.png", width=6.4)
    add_figure(doc, "4.3", "Study group room interface preview (illustration)", TMP / "ui_room.png", width=6.4)

    add_heading(doc, "4.5 Testing")
    add_body(doc, "Testing was divided into static checks and focused unit checks. Frontend ESLint completed without errors or warnings and the Vite production build succeeded. Backend JavaScript files passed Node syntax checks. The Node test runner executed two authentication middleware tests: rejecting a request without a token and accepting a valid signed token.")
    add_body(doc, "Database-backed API integration could not be completed in this environment because the configured MongoDB hostname did not resolve. Therefore, registration, group operations, uploads, quizzes, bookings, and multi-client real-time behaviour are recorded as not executed rather than assumed to pass.", first=False)
    add_table(doc, "Table 4.8 Test and verification results", ["No.", "Test / check", "Expected result", "Observed result"], [
      ("1", "Frontend ESLint", "No lint errors", "Pass"),
      ("2", "Frontend production build", "Vite produces distributable assets", "Pass"),
      ("3", "Backend syntax checks", "All JavaScript files parse", "Pass"),
      ("4", "Auth middleware: missing token", "Request receives 401 and does not continue", "Pass; automated test"),
      ("5", "Auth middleware: valid token", "User ID is attached and next is called", "Pass; automated test"),
      ("6", "Register and login against MongoDB", "User saved and cookie issued", "Not executed; database DNS unavailable"),
      ("7", "Create/join group and access resources", "Member can access; non-member is rejected", "Not executed; database unavailable"),
      ("8", "ImageKit upload", "File URL and metadata are saved", "Not executed; external integration unavailable"),
      ("9", "Quiz submission and leaderboard", "Server scores answers and lists attempts", "Not executed; database unavailable"),
      ("10", "Multi-client chat and whiteboard", "Events reach other group clients", "Not executed; live server unavailable"),
      ("11", "PeerJS video call", "Permitted peers exchange media", "Not executed; browser/media test required")], [0.5, 1.8, 2.55, 1.95], 7.7)

    # CHAPTER 5
    add_chapter(doc, 5, "Conclusion and Future Scope")
    add_heading(doc, "5.1 Conclusion")
    add_body(doc, "StudySync brings several peer-learning activities into a shared study-group workspace. The project includes account registration and login, group creation and invite-code joining, resource uploads, quiz creation and scoring, tutor profiles and bookings, group chat, a collaborative whiteboard, and a video-room workflow. Its architecture separates the React interface, Express API, data models, external file storage, and real-time connections.")
    add_body(doc, "The project demonstrates how common web technologies can be combined to support collaborative learning. The implementation and automated checks provide a foundation for further development. The live database-backed workflows still need integration testing in an environment where MongoDB and the other external services are reachable. The report therefore distinguishes completed static and unit checks from system behaviour that has not yet been verified.")

    add_heading(doc, "5.2 Limitations")
    for text in [
      "Chat history is stored in process memory, so it does not survive backend restarts.",
      "The live server depends on a configured MongoDB connection; the current startup path exits when the database connection fails.",
      "The current automated test suite contains only two authentication middleware unit tests; API integration and multi-user tests remain to be added.",
      "Socket event handlers need socket authentication and group membership checks before production use.",
      "Upload size, file type, and rate limits need explicit validation and operational policy.",
      "Tutor booking validation and conflict handling need stronger checks for date ranges and concurrent requests.",
      "Dashboard counts and some tutor presentation values are demonstration UI values rather than live aggregated metrics.",
      "The video feature requires secure browser media permissions, a reachable PeerJS signalling service, and suitable network traversal support."]:
        add_bullet(doc, text)

    add_heading(doc, "5.3 Future Enhancement")
    add_heading(doc, "Persistent Chat and Notifications", level=3)
    add_body(doc, "Store messages in MongoDB with sender, group, timestamp, and message text. Add pagination and unread indicators so a user can return to a conversation after reconnecting.")
    add_heading(doc, "Stronger Security and Validation", level=3)
    add_body(doc, "Validate request bodies and file uploads, authenticate Socket.IO connections, verify group membership before real-time room joins, add rate limits, and use role-based permissions for administrative actions.")
    add_heading(doc, "Reliable Tutor Booking", level=3)
    add_body(doc, "Add server-side date validation, timezone handling, booking status, cancellation rules, atomic conflict prevention, and calendar integration. A payment workflow should be added only with clear fee, refund, and privacy requirements.")
    add_heading(doc, "Search, Accessibility, and Mobile Experience", level=3)
    add_body(doc, "Add searchable resource and quiz lists, keyboard and screen-reader support, improved mobile layouts, and optional multilingual interface text. User feedback should guide the improvements rather than assuming a single study workflow.")
    add_heading(doc, "Deployment and Operations", level=3)
    add_body(doc, "Add a health/readiness endpoint, structured logs, monitoring, backups, and a tested deployment configuration. Separate the API, database, media service, and real-time scaling plan clearly. Load testing should measure room sizes, file upload behaviour, and video limits.")

    add_heading(doc, "5.4 Application of the Project")
    for text in [
      "College study circles can create subject-based groups and share notes and practice quizzes.",
      "Remote classmates can hold a video study session and use the shared canvas to explain problems.",
      "Peer mentors can publish tutor profiles and accept booking requests through the platform.",
      "Small learning communities can use a group workspace to coordinate revision sessions and track quiz performance."]:
        add_bullet(doc, text)

    add_heading(doc, "5.5 Social Impact and Sustainability")
    add_body(doc, "A central study space can reduce the effort of coordinating learning activities across several applications and can support learners who cannot meet in person. Shared quizzes and peer tutoring may encourage participation and knowledge exchange. The platform’s educational value depends on accessible design, dependable infrastructure, respectful group behaviour, and protection of personal information.")
    add_body(doc, "For sustainability, the system should avoid storing unnecessary personal data, provide a way to manage or remove user content, and define retention for messages and uploaded files. Efficient file limits, backups, transparent service costs, and accessible alternatives for users without cameras or high-bandwidth connections should be considered before wider deployment.")

    # CHAPTER 6 references
    add_chapter(doc, 6, "Reference and Bibliography")
    references = [
      "[1] React. (n.d.). Quick Start. React documentation. https://react.dev/learn",
      "[2] React Router. (n.d.). React Router documentation. https://reactrouter.com/",
      "[3] Redux Toolkit. (n.d.). Redux Toolkit documentation. https://redux-toolkit.js.org/",
      "[4] Node.js. (n.d.). Introduction to Node.js. https://nodejs.org/learn/getting-started/introduction-to-nodejs",
      "[5] Express.js. (n.d.). Using middleware. https://expressjs.com/guide/using-middleware/",
      "[6] MongoDB, Inc. (n.d.). MongoDB Manual. https://www.mongodb.com/docs/manual/",
      "[7] Mongoose. (n.d.). Models. Mongoose documentation. https://mongoosejs.com/docs/models.html",
      "[8] Socket.IO. (n.d.). Rooms. Socket.IO documentation. https://socket.io/docs/v4/rooms/",
      "[9] PeerJS. (n.d.). Getting started. PeerJS documentation. https://peerjs.com/client/getting-started",
      "[10] Jones, M., Bradley, J., & Sakimura, N. (2015). JSON Web Token (JWT), RFC 7519. Internet Engineering Task Force. https://www.rfc-editor.org/rfc/rfc7519",
      "[11] Vite. (n.d.). Getting Started. https://vite.dev/guide/",
      "[12] ImageKit. (n.d.). ImageKit developer documentation. https://docs.imagekit.io/",
      "[13] StudySync project source code. Frontend and backend modules, routes, controllers, models, and socket handlers. Local project repository, accessed for this report.",
      "[14] Curiosity of Life Report. User-supplied project report PDF, used as a formatting and section-organisation reference."
    ]
    for ref in references:
        p = add_para(doc, ref, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=10.5, after=8, first=0)
        p.paragraph_format.left_indent = Inches(0.28)
        p.paragraph_format.first_line_indent = Inches(-0.28)

    # Tell Word to refresh page fields and contents fields on open.
    settings = doc.settings.element
    update = settings.find(qn("w:updateFields"))
    if update is None:
        update = OxmlElement("w:updateFields")
        settings.append(update)
    update.set(qn("w:val"), "true")

    doc.core_properties.title = "StudySync: A Collaborative Web Platform for Group Learning"
    doc.core_properties.subject = "Project report / thesis draft"
    doc.core_properties.author = "[STUDENT NAME]"
    doc.save(OUT)
    print(OUT)


if __name__ == "__main__":
    main()
