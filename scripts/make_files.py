"""Makes the files of the tests with real programs: each one with something left in it, and a clean twin.

    pip install openpyxl xlsxwriter python-docx python-pptx reportlab pypdf pikepdf pillow piexif
    python scripts/make_files.py          # also needs LibreOffice (soffice) and qpdf

Everything in them is made up. Every hidden thing holds a word that begins with
"SECRET", so that a test can ask for the thing itself and not only for a title.
"""

from __future__ import annotations

import io
import json
import shutil
import subprocess
import sys
import tempfile
import zipfile
from collections.abc import Callable
from pathlib import Path

import openpyxl
import piexif
import pikepdf
import xlsxwriter
from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill
from PIL import Image, PngImagePlugin
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Emu
from pptx.util import Inches as PInches
from pypdf import PdfReader, PdfWriter
from pypdf.annotations import Rectangle, Text
from pypdf.generic import DecodedStreamObject, NameObject
from reportlab.pdfgen import canvas

OUT = Path(sys.argv[1] if len(sys.argv) > 1 else Path(__file__).parent.parent / "test/files")
MANIFEST: list[dict[str, object]] = []


def case(name: str, title: str, dirty: Callable[[Path], None], clean: Callable[[Path], None],
         *, secret: str = "SECRET", resave: bool = False) -> None:  # fmt: skip
    """``resave``: also let LibreOffice open and save both, so another program wrote them."""
    stem, dot, end = name.rpartition(".")
    for state, make in (("left", dirty), ("clean", clean)):
        path = OUT / f"{stem}.{state}{dot}{end}"
        make(path)
        MANIFEST.append({"file": path.name, "title": title, "secret": secret, "left": state == "left"})
        if resave:
            again = OUT / f"{stem}-libreoffice.{state}{dot}{end}"
            with tempfile.TemporaryDirectory() as folder:
                shutil.copy(path, Path(folder) / f"in.{end}")
                office(Path(folder) / f"in.{end}", end, Path(folder) / "out")
                shutil.copy(Path(folder) / f"out/in.{end}", again)
            MANIFEST.append({"file": again.name, "title": title, "secret": secret, "left": state == "left"})


def office(path: Path, to: str, folder: Path) -> None:
    subprocess.run(["soffice", "--headless", "--convert-to", to, "--outdir", str(folder), str(path)],
                   check=True, capture_output=True, timeout=120)  # fmt: skip


def rezip(path: Path, change: Callable[[dict[str, bytes]], None]) -> None:
    with zipfile.ZipFile(path) as archive:
        members = {n: archive.read(n) for n in archive.namelist()}
    change(members)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in members.items():
            archive.writestr(name, data)


# ---- Word -----------------------------------------------------------------------


def letter(change: Callable[[Document], None] | None = None) -> Callable[[Path], None]:
    def make(path: Path) -> None:
        doc = Document()
        doc.core_properties.author = ""
        doc.add_heading("Offer", 1)
        doc.add_paragraph("We offer the machine for 40,000 lira.")
        table = doc.add_table(1, 1)  # white on dark blue: an ordinary heading
        cell = table.rows[0].cells[0]
        cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:fill="1F3864"/>'))
        cell.paragraphs[0].add_run("Price list").font.color.rgb = RGBColor(255, 255, 255)
        if change:
            change(doc)
        doc.save(path)

    return make


def tracked(doc: Document) -> None:
    p = doc.add_paragraph("The lowest price is ")
    p._p.append(parse_xml(
        f'<w:del {nsdecls("w")} w:id="1" w:author="Deniz" w:date="2026-05-04T09:00:00Z"><w:r><w:delText '
        'xml:space="preserve">SECRET 31,000 lira</w:delText></w:r></w:del>'))  # fmt: skip
    p._p.append(parse_xml(
        f'<w:ins {nsdecls("w")} w:id="2" w:author="Deniz" w:date="2026-05-04T09:01:00Z"><w:r><w:t>'
        'to be agreed</w:t></w:r></w:ins>'))  # fmt: skip


def hidden_text(doc: Document) -> None:
    doc.add_paragraph().add_run("SECRET margin 40 percent").font.hidden = True


def white_text(doc: Document) -> None:
    doc.add_paragraph().add_run("SECRET in white").font.color.rgb = RGBColor(255, 255, 255)
    doc.add_paragraph().add_run("SECRET and tiny").font.size = Pt(1)


def comment(doc: Document) -> None:
    p = doc.add_paragraph("Delivery in May.")
    doc.add_comment(p.runs, text="SECRET they will wait until June", author="Deniz", initials="D")


def cropped(doc: Document, *, whole: bool = True) -> None:
    doc.add_picture(io.BytesIO(photo()), width=Inches(2))
    if whole:
        fill = doc.element.body.iter(qn("pic:blipFill"))
        crop = OxmlElement("a:srcRect")
        crop.set("r", "50000")
        next(fill).insert(1, crop)


def names(doc: Document) -> None:
    doc.core_properties.author = "SECRET Deniz Kaya"


# ---- Excel ----------------------------------------------------------------------


def book(change: Callable[[openpyxl.Workbook], None] | None = None) -> Callable[[Path], None]:
    def make(path: Path) -> None:
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = "Prices"
        for row in (("Item", "Price"), ("lamp", 40), ("chair", 90)):
            sheet.append(row)
        sheet["A1"].font = Font(color="FFFFFFFF")
        sheet["A1"].fill = PatternFill("solid", fgColor="FF1F3864")
        if change:
            change(wb)
        wb.save(path)

    return make


def hidden_sheet(state: str) -> Callable[[openpyxl.Workbook], None]:
    def change(wb: openpyxl.Workbook) -> None:
        sheet = wb.create_sheet("Costs")
        sheet.append(("SECRET lamp costs us", 12))
        sheet.sheet_state = state

    return change


def hidden_rows(wb: openpyxl.Workbook) -> None:
    wb.active.append(("SECRET row", 1))
    wb.active.row_dimensions[4].hidden = True


def hidden_column(wb: openpyxl.Workbook) -> None:
    wb.active["C2"] = "SECRET column"
    wb.active.column_dimensions["C"].hidden = True


def white_cells(wb: openpyxl.Workbook) -> None:
    wb.active["D9"] = "SECRET in white"
    wb.active["D9"].font = Font(color="FFFFFFFF")
    wb.active["D10"] = "SECRET without a format"
    wb.active["D10"].number_format = ";;;"


def cell_note(wb: openpyxl.Workbook) -> None:
    wb.active["B2"].comment = Comment("SECRET ask for more", "Deniz")


def written_by_xlsxwriter(*, hide: bool) -> Callable[[Path], None]:
    def make(path: Path) -> None:
        wb = xlsxwriter.Workbook(str(path))
        first = wb.add_worksheet("Prices")
        first.write_row(0, 0, ["lamp", 40])
        if hide:
            costs = wb.add_worksheet("Costs")
            costs.write_row(0, 0, ["SECRET lamp costs us", 12])
            costs.very_hidden()
        wb.close()

    return make


def with_pivot(path: Path) -> None:
    book()(path)
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

    def change(members: dict[str, bytes]) -> None:
        members["xl/pivotCache/pivotCacheDefinition1.xml"] = (
            f'<pivotCacheDefinition xmlns="{main}"><cacheFields count="2"><cacheField name="person"><sharedItems>'
            '<s v="SECRET Ada"/><s v="Ben"/></sharedItems></cacheField><cacheField name="salary"/></cacheFields>'
            "</pivotCacheDefinition>").encode()  # fmt: skip
        members["xl/pivotCache/pivotCacheRecords1.xml"] = (
            f'<pivotCacheRecords xmlns="{main}" count="2"><r><x v="0"/><n v="91000"/></r><r><x v="1"/><n v="85000"/>'
            "</r></pivotCacheRecords>").encode()  # fmt: skip

    rezip(path, change)


def with_orphan(path: Path) -> None:
    written_by_xlsxwriter(hide=False)(path)

    def change(members: dict[str, bytes]) -> None:
        strings = members["xl/sharedStrings.xml"].decode()
        members["xl/sharedStrings.xml"] = strings.replace("</sst>", "<si><t>SECRET deleted cell</t></si></sst>").encode()

    rezip(path, change)


def with_link(path: Path) -> None:
    book()(path)

    def change(members: dict[str, bytes]) -> None:
        members["xl/externalLinks/externalLink1.xml"] = (
            b'<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook><sheetDataSet>'
            b'<sheetData sheetId="0"><row r="1"><cell r="A1"><v>SECRET 91000</v></cell></row></sheetData></sheetDataSet>'
            b"</externalBook></externalLink>")  # fmt: skip
        members["xl/externalLinks/_rels/externalLink1.xml.rels"] = (
            b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" '
            b'Type="x/externalLinkPath" Target="file:///C:\\Users\\deniz\\Salaries.xlsx" TargetMode="External"/></Relationships>')  # fmt: skip

    rezip(path, change)


# ---- PowerPoint --------------------------------------------------------------------


def deck(change: Callable[[object], None] | None = None) -> Callable[[Path], None]:
    def make(path: Path) -> None:
        pres = Presentation()
        pres.core_properties.author = ""
        slide = pres.slides.add_slide(pres.slide_layouts[1])
        slide.shapes.title.text = "Our year"
        slide.placeholders[1].text = "It went well."
        if change:
            change(pres)
        pres.save(path)

    return make


def slide_hidden(pres: object) -> None:
    slide = pres.slides.add_slide(pres.slide_layouts[1])
    slide.shapes.title.text = "SECRET layoffs"
    slide._element.set("show", "0")


def slide_notes(pres: object) -> None:
    pres.slides[0].notes_slide.notes_text_frame.text = "SECRET do not mention the fine"


def slide_beside(pres: object) -> None:
    box = pres.slides[0].shapes.add_textbox(pres.slide_width + PInches(1), PInches(1), PInches(3), PInches(1))
    box.text_frame.text = "SECRET old numbers"


def slide_chart(pres: object) -> None:
    data = CategoryChartData()
    data.categories = ["2025", "2026"]
    data.add_series("SECRET profit by customer", (3, 5))
    pres.slides[0].shapes.add_chart(XL_CHART_TYPE.PIE, Emu(0), Emu(0), PInches(3), PInches(3), data)


# ---- PDF ---------------------------------------------------------------------------


def paper(draw: Callable[[canvas.Canvas], None] | None = None) -> Callable[[Path], None]:
    def make(path: Path) -> None:
        c = canvas.Canvas(str(path), invariant=True)
        c.setFillColorRGB(0.12, 0.22, 0.39)
        c.rect(60, 740, 300, 30, fill=1, stroke=0)
        c.setFillColorRGB(1, 1, 1)
        c.drawString(70, 750, "White on blue: an ordinary heading")
        c.setFillColorRGB(0, 0, 0)
        c.drawString(70, 700, "The report of the committee.")
        c.saveState()
        c.setFillAlpha(0.35)
        c.setFillColorRGB(1, 1, 0)
        c.rect(68, 696, 120, 14, fill=1, stroke=0)  # a highlighter hides nothing
        c.restoreState()
        if draw:
            draw(c)
        c.save()

    return make


def black_box(c: canvas.Canvas) -> None:
    c.drawString(70, 600, "The witness is SECRET Ada Kaya of Izmir.")
    c.rect(150, 595, 130, 16, fill=1, stroke=0)


def black_box_done_right(c: canvas.Canvas) -> None:
    c.drawString(70, 600, "The witness is")
    c.rect(150, 595, 130, 16, fill=1, stroke=0)


def box_inside_a_form(c: canvas.Canvas) -> None:
    c.beginForm("stamp")
    c.translate(20, 40)
    c.rotate(5)
    c.scale(2, 2)
    c.drawString(0, 0, "SECRET turned and scaled")
    c.rect(-3, -4, 160, 14, fill=1, stroke=0)
    c.endForm()
    c.doForm("stamp")


def picture_over_text(c: canvas.Canvas) -> None:
    from reportlab.lib.utils import ImageReader

    c.drawString(70, 500, "SECRET under a picture")
    c.drawImage(ImageReader(Image.new("RGB", (40, 10), "black")), 60, 490, 200, 30)


def white_words(c: canvas.Canvas) -> None:
    c.setFillColorRGB(1, 1, 1)
    c.drawString(70, 400, "SECRET in white")
    c.setFillColorRGB(0, 0, 0)
    c.rect(60, 300, 200, 20, fill=1, stroke=0)
    c.drawString(70, 305, "SECRET black on black")


def changed_by_pypdf(work: Callable[[PdfWriter], None], *, incremental: bool = False) -> Callable[[Path], None]:
    def make(path: Path) -> None:
        paper()(path)
        writer = PdfWriter(path, incremental=True) if incremental else PdfWriter(clone_from=path)
        work(writer)
        writer.write(path)

    return make


def earlier_version(path: Path) -> None:
    paper(lambda c: c.drawString(70, 640, "SECRET first offer 31,000"))(path)
    new = io.BytesIO()
    paper_bytes = canvas.Canvas(new, invariant=True)
    paper_bytes.drawString(70, 640, "Offer 40,000")
    paper_bytes.save()
    writer = PdfWriter(path, incremental=True)
    stream = DecodedStreamObject()
    stream.set_data(PdfReader(new).pages[0].get_contents().get_data())
    writer.pages[0][NameObject("/Contents")] = writer._add_object(stream)
    writer.write(path)


def cropped_page(*, secret: bool) -> Callable[[Path], None]:
    def make(path: Path) -> None:
        paper(lambda c: c.drawString(70, 40, "SECRET footer 4711") if secret else None)(path)
        writer = PdfWriter(clone_from=path)
        writer.pages[0].cropbox.lower_left = (0, 100)
        writer.write(path)

    return make


def layer(*, secret: bool) -> Callable[[Path], None]:
    def make(path: Path) -> None:
        paper()(path)
        with pikepdf.open(path, allow_overwriting_input=True) as pdf:
            group = pdf.make_indirect(pikepdf.Dictionary(Type=pikepdf.Name.OCG, Name="prices"))
            state = pikepdf.Dictionary(OFF=[group] if secret else [], ON=[] if secret else [group])
            pdf.Root.OCProperties = pikepdf.Dictionary(OCGs=[group], D=state)
            page = pdf.pages[0]
            page.Resources.Properties = pikepdf.Dictionary(MC0=group)
            text = b"SECRET layer" if secret else b"shown layer"
            font = str(next(iter(page.Resources.Font.keys()))).encode()
            page.contents_add(b"/OC /MC0 BDC BT " + font + b" 12 Tf 70 200 Td (" + text + b") Tj ET EMC")
            pdf.save(path)

    return make


def from_word(change: Callable[[Document], None] | None = None) -> Callable[[Path], None]:
    """The way most PDF files are made."""

    def make(path: Path) -> None:
        with tempfile.TemporaryDirectory() as folder:
            letter(change)(Path(folder) / "in.docx")
            office(Path(folder) / "in.docx", "pdf", Path(folder))
            shutil.copy(Path(folder) / "in.pdf", path)

    return make


def linearised(path: Path) -> None:
    paper()(path)
    subprocess.run(["qpdf", "--linearize", "--replace-input", str(path)], check=True)


def scan(c: canvas.Canvas) -> None:
    text = c.beginText(70, 550)
    text.setTextRenderMode(3)
    text.textLine("words found by text recognition")
    c.drawText(text)


# ---- pictures ------------------------------------------------------------------------


def photo(size: tuple[int, int] = (200, 100), exif: bytes = b"") -> bytes:
    out = io.BytesIO()
    image = Image.linear_gradient("L").resize(size).convert("RGB")
    image.save(out, "JPEG", exif=exif) if exif else image.save(out, "JPEG")
    return out.getvalue()


def place() -> bytes:
    gps = {1: b"N", 2: ((41, 1), (0, 1), (2952, 100)), 3: b"E", 4: ((28, 1), (58, 1), (4212, 100))}
    return piexif.dump({"0th": {271: b"Phone", 315: b"SECRET Deniz"}, "GPS": gps, "Exif": {}, "1st": {}})


def with_old_preview() -> bytes:
    small = io.BytesIO()
    Image.new("RGB", (120, 160), "red").save(small, "JPEG")
    return photo((200, 100), piexif.dump({"0th": {}, "1st": {}, "thumbnail": small.getvalue()}))


def generated(path: Path) -> None:
    info = PngImagePlugin.PngInfo()
    info.add_text("parameters", "SECRET a castle in the fog, seed 7")
    Image.new("RGB", (20, 20), "teal").save(path, pnginfo=info)


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    for old in OUT.glob("*"):
        old.unlink()
    for name, title, change, again in (
        ("word-deleted.docx", "Deleted text", tracked, True),
        ("word-hidden.docx", "Hidden text", hidden_text, True),
        ("word-white.docx", "Text nobody can see", white_text, True),
        ("word-comment.docx", "Comments", comment, True),
        ("word-author.docx", "Names in the properties", names, False),
    ):
        case(name, title, letter(change), letter(), resave=again)
    case("word-cropped.docx", "cropped pictures", letter(cropped),
         letter(lambda d: cropped(d, whole=False)), secret="stored whole", resave=True)  # fmt: skip
    for name, title, change, again in (
        ("excel-hidden-sheet.xlsx", "A hidden sheet", hidden_sheet("hidden"), True),
        ("excel-very-hidden.xlsx", "does not even list", hidden_sheet("veryHidden"), False),
        ("excel-rows.xlsx", "Hidden rows", hidden_rows, True),
        ("excel-column.xlsx", "Hidden columns", hidden_column, True),
        ("excel-white.xlsx", "Cells nobody can see", white_cells, True),
        ("excel-note.xlsx", "Comments", cell_note, True),
    ):
        case(name, title, book(change), book(), resave=again)
    case("excel-xlsxwriter.xlsx", "does not even list", written_by_xlsxwriter(hide=True), written_by_xlsxwriter(hide=False))
    case("excel-pivot.xlsx", "behind a pivot table", with_pivot, book())
    case("excel-orphan.xlsx", "no longer exist", with_orphan, written_by_xlsxwriter(hide=False))
    case("excel-link.xlsx", "from another workbook", with_link, book())
    for name, title, change in (
        ("slides-hidden.pptx", "A hidden slide", slide_hidden), ("slides-notes.pptx", "Notes of the speaker", slide_notes),
        ("slides-beside.pptx", "beside the slide", slide_beside),
    ):  # fmt: skip
        case(name, title, deck(change), deck(), resave=True)
    case("slides-chart.pptx", "A whole file inside", deck(slide_chart), deck())
    case("pdf-box.pdf", "under a box", paper(black_box), paper(black_box_done_right))
    case("pdf-box-form.pdf", "under a box", paper(box_inside_a_form), paper())
    case("pdf-picture.pdf", "under a box or a picture", paper(picture_over_text), paper())
    case("pdf-white.pdf", "in the colour of", paper(white_words), paper())
    case("pdf-box-comment.pdf", "under a box",
         changed_by_pypdf(lambda w: (w.pages[0].merge_page(secret_line()), w.add_annotation(0, Rectangle(rect=(60, 630, 330, 660), interior_color="000000")))),
         changed_by_pypdf(lambda w: w.add_annotation(0, Rectangle(rect=(60, 630, 330, 660), interior_color="000000"))))  # fmt: skip
    case("pdf-earlier.pdf", "earlier version", earlier_version, paper())
    case("pdf-cropped.pdf", "beside the visible page", cropped_page(secret=True), cropped_page(secret=False))
    case("pdf-layer.pdf", "switched off", layer(secret=True), layer(secret=False))
    case("pdf-comment.pdf", "Comments",
         changed_by_pypdf(lambda w: w.add_annotation(0, Text(text="SECRET pay later", rect=(50, 50, 70, 70)))),
         changed_by_pypdf(lambda w: None))  # fmt: skip
    case("pdf-attachment.pdf", "attached to the PDF",
         changed_by_pypdf(lambda w: w.add_attachment("SECRET.xlsx", b"x" * 40)), changed_by_pypdf(lambda w: None))
    case("pdf-white-word.pdf", "in the colour of", from_word(white_text), from_word())
    case("pdf-web.pdf", "earlier version", earlier_version, linearised)
    case("pdf-photo.pdf", "The place where", from_photo(place()), from_photo(b""), secret="41.00820")
    case("photo-place.jpg", "The place where", lambda p: p.write_bytes(photo(exif=place())), lambda p: p.write_bytes(photo()), secret="41.00820, 28.97837")
    case("photo-preview.jpg", "before it was cropped", lambda p: p.write_bytes(with_old_preview()), lambda p: p.write_bytes(photo()), secret="120 × 160")
    case("photo-film.jpg", "A film behind", lambda p: p.write_bytes(photo() + b"\0\0\0\x18ftypmp42" + b"\0" * 5000), lambda p: p.write_bytes(photo()), secret="5,012 bytes")
    case("picture-prompt.png", "instructions for the picture generator", generated, lambda p: Image.new("RGB", (20, 20), "teal").save(p))
    case("picture-behind.png", "Data behind the end", lambda p: (generated_plain(p), p.write_bytes(p.read_bytes() + b"old picture " * 40)), generated_plain, secret="480 bytes")
    case("picture-place.webp", "The place where", lambda p: Image.new("RGB", (20, 20)).save(p, exif=place()), lambda p: Image.new("RGB", (20, 20)).save(p), secret="41.00820")
    (OUT / "manifest.json").write_text(json.dumps(MANIFEST, indent=1), encoding="utf-8")
    (OUT / "scan.pdf").unlink(missing_ok=True)
    paper(scan)(OUT / "scan.pdf")
    examples(Path(__file__).parent.parent / "site/examples")
    print(len(MANIFEST), "files,", sum(p.stat().st_size for p in OUT.glob("*")) // 1024, "KB")


def examples(folder: Path) -> None:
    """The five files that the page offers to try."""
    folder.mkdir(exist_ok=True)
    doc = Document()
    doc.core_properties.author = "Deniz Kaya"
    doc.add_heading("Offer for the packing machine", 1)
    p = doc.add_paragraph("Our price is 48,000 lira, delivery in May. ")
    p._p.append(parse_xml(
        f'<w:del {nsdecls("w")} w:id="1" w:author="Deniz Kaya" w:date="2026-05-04T09:00:00Z"><w:r><w:delText '
        'xml:space="preserve">If they hesitate we go down to 39,000.</w:delText></w:r></w:del>'))  # fmt: skip
    doc.add_comment(p.runs, text="They have no other offer. Do not hurry.", author="Mert Aydın", initials="MA")
    doc.save(folder / "offer.docx")

    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Prices"
    for row in (("Item", "Price", "We pay"), ("lamp", 400, 95), ("chair", 900, 210), ("table", 2400, 640)):
        sheet.append(row)
    sheet.column_dimensions["C"].hidden = True
    staff = wb.create_sheet("Salaries")
    for row in (("Ada Yılmaz", 91000), ("Ben Demir", 68000)):
        staff.append(row)
    staff.sheet_state = "veryHidden"
    wb.properties.creator = "Deniz Kaya"
    wb.save(folder / "price-list.xlsx")

    c = canvas.Canvas(str(folder / "report.pdf"), invariant=True)
    c.setFont("Helvetica", 12)
    c.drawString(70, 740, "Report of the committee, 12 March 2026")
    c.drawString(70, 700, "The complaint was made by Selin Arslan of the night shift.")
    c.drawString(70, 680, "The committee proposes a warning.")
    start = 70 + c.stringWidth("The complaint was made by ", "Helvetica", 12)
    c.rect(start - 2, 696, c.stringWidth("Selin Arslan", "Helvetica", 12) + 4, 14, fill=1, stroke=0)
    c.save()

    pres = Presentation()
    pres.core_properties.author = "Deniz Kaya"
    slide = pres.slides.add_slide(pres.slide_layouts[1])
    slide.shapes.title.text = "Our year"
    slide.placeholders[1].text = "It went well."
    slide.notes_slide.notes_text_frame.text = "Do not mention the fine. If somebody asks, the answer is no comment."
    data = CategoryChartData()
    data.categories = ["North hospital", "City bus company"]
    data.add_series("Profit", (310000, 120000))
    slide.shapes.add_chart(XL_CHART_TYPE.PIE, PInches(6), PInches(3), PInches(3), PInches(3), data)
    pres.save(folder / "our-year.pptx")

    Image.linear_gradient("L").resize((640, 400)).convert("RGB").save(folder / "photo.jpg", exif=place_of("Selin Arslan"))


def place_of(name: str) -> bytes:
    gps = {1: b"N", 2: ((41, 1), (0, 1), (2952, 100)), 3: b"E", 4: ((28, 1), (58, 1), (4212, 100))}
    return piexif.dump({"0th": {271: b"Phone", 315: name.encode()}, "GPS": gps, "Exif": {}, "1st": {}})


def generated_plain(path: Path) -> None:
    Image.new("RGB", (20, 20), "teal").save(path)


def from_photo(exif: bytes) -> Callable[[Path], None]:
    def make(path: Path) -> None:
        with tempfile.TemporaryDirectory() as folder:
            picture = Path(folder) / "p.jpg"
            picture.write_bytes(photo(exif=exif))
            paper(lambda c: c.drawString(10, 10, "x"))(path)
            with pikepdf.open(path, allow_overwriting_input=True) as pdf:
                image = pikepdf.Stream(pdf, picture.read_bytes(), Type=pikepdf.Name.XObject, Subtype=pikepdf.Name.Image,
                                       Width=200, Height=100, ColorSpace=pikepdf.Name.DeviceRGB, BitsPerComponent=8,
                                       Filter=pikepdf.Name.DCTDecode)  # fmt: skip
                pdf.pages[0].Resources.XObject = pikepdf.Dictionary(P=image)
                pdf.pages[0].contents_add(b"q 200 0 0 100 300 300 cm /P Do Q")
                pdf.save(path)

    return make


def secret_line() -> object:
    out = io.BytesIO()
    c = canvas.Canvas(out, invariant=True)
    c.drawString(70, 640, "SECRET under a comment box")
    c.save()
    return PdfReader(out).pages[0]


if __name__ == "__main__":
    main()
