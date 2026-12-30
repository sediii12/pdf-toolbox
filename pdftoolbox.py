"""PDF Toolbox conversion code. app.py runs this in a separate process, so the
memory it needs goes back to Windows as soon as a job finishes."""
import html, io, re, tempfile
from pathlib import Path

import pymupdf as fitz

OFFICE = {".doc": "Word", ".docx": "Word", ".rtf": "Word",
          ".xls": "Excel", ".xlsx": "Excel", ".ppt": "PowerPoint", ".pptx": "PowerPoint"}
IMAGES = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff"}
LEVELS = {"Low": (200, 150, 85), "Medium": (150, 110, 70), "High": (110, 80, 50)}


def out_path(folder, name):
    """Never overwrite an existing file."""
    p, n = folder / name, 1
    while p.exists():
        p = folder / f"{Path(name).stem}_{n}{Path(name).suffix}"
        n += 1
    return p


def open_pdf(path, pw):
    doc = fitz.open(path)
    if doc.needs_pass and not doc.authenticate(pw):
        raise ValueError("wrong or missing password")
    return doc


def pages(doc, spec):
    """'1-3,5' -> [0,1,2,4]. Blank means every page."""
    if not spec.strip():
        return list(range(doc.page_count))
    result = []
    for part in spec.split(","):
        m = re.fullmatch(r"\s*(\d+)\s*(?:-\s*(\d+)\s*)?", part)
        if not m:
            raise ValueError(f"can't read the pages '{part.strip()}'. Use a form like 1-3,5")
        a, b = int(m[1]), int(m[2] or m[1])
        if not 1 <= a <= b <= doc.page_count:
            raise ValueError(f"pages {part.strip()} not found, this file has {doc.page_count}")
        result += range(a - 1, b)
    return result


def save_pages(doc, numbers, target):
    new = fitz.open()
    for n in numbers:
        new.insert_pdf(doc, from_page=n, to_page=n)
    new.save(target, garbage=3, deflate=True)


def html_to_pdf(markup, base, target):
    story = fitz.Story(html=markup, archive=str(base))
    writer = fitz.DocumentWriter(str(target))
    page = fitz.paper_rect("a4")
    more = True
    while more:
        device = writer.begin_page(page)
        more, _ = story.place(page + (36, 36, -36, -36))
        story.draw(device)
        writer.end_page()
    writer.close()


def office_to_pdf(src, target, kind):
    import win32com.client  # needs Microsoft Office
    try:
        app = win32com.client.DispatchEx(f"{kind}.Application")
    except Exception:
        raise ValueError(f"this needs Microsoft {kind} installed on your PC")
    src, target = str(src.resolve()), str(target.resolve())
    try:
        if kind == "Word":
            f = app.Documents.Open(src, ReadOnly=True)
            f.ExportAsFixedFormat(target, 17)
            f.Close(False)
        elif kind == "Excel":
            f = app.Workbooks.Open(src, ReadOnly=True)
            f.ExportAsFixedFormat(0, target)
            f.Close(False)
        else:
            f = app.Presentations.Open(src, ReadOnly=True, WithWindow=False)
            f.SaveAs(target, 32)
            f.Close()
    finally:
        # PowerPoint is shared: don't close the user's open slides
        if kind != "PowerPoint" or app.Presentations.Count == 0:
            app.Quit()


def to_pdf(src, folder):
    target = out_path(folder, src.stem + ".pdf")
    ext = src.suffix.lower()
    if ext in OFFICE:
        office_to_pdf(src, target, OFFICE[ext])
    elif ext in IMAGES:
        fitz.open("pdf", fitz.open(src).convert_to_pdf()).save(target)
    elif ext in (".html", ".htm", ".txt"):
        text = src.read_text("utf-8-sig", errors="replace")
        if ext == ".txt":
            text = f'<div style="white-space:pre-wrap">{html.escape(text)}</div>'
        html_to_pdf(text, src.parent, target)
    elif ext == ".pdf":
        return src
    else:
        raise ValueError("unsupported file type")
    return target


def to_word(src, folder, o):
    open_pdf(src, o["pw"]).close()  # gives a clear message if the password is wrong
    from light_word import load_converter
    c = load_converter()(str(src), password=o["pw"])
    c.convert(str(out_path(folder, src.stem + ".docx")))
    c.close()


def to_excel(src, folder, o):
    import openpyxl
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    book = openpyxl.Workbook()
    book.remove(book.active)
    for page in open_pdf(src, o["pw"]):
        sheet = book.create_sheet(f"Page {page.number + 1}")
        rows = [r for t in page.find_tables().tables for r in t.extract()]
        for row in rows or [[line] for line in page.get_text().splitlines()]:
            sheet.append([ILLEGAL_CHARACTERS_RE.sub("", v or "") for v in row])
            for cell in sheet[sheet.max_row]:
                if str(cell.value).startswith("="):
                    cell.data_type = "s"  # keep as text, not a formula
    book.save(out_path(folder, src.stem + ".xlsx"))


def to_ppt(src, folder, o):
    from pptx import Presentation
    doc = open_pdf(src, o["pw"])
    deck = Presentation()
    deck.slide_width = int(doc[0].rect.width * 12700)
    deck.slide_height = int(doc[0].rect.height * 12700)
    for page in doc:
        scale = min(deck.slide_width / page.rect.width, deck.slide_height / page.rect.height)
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide.shapes.add_picture(io.BytesIO(page.get_pixmap(dpi=150).tobytes("png")),
                                 0, 0, int(page.rect.width * scale), int(page.rect.height * scale))
    deck.save(out_path(folder, src.stem + ".pptx"))


def to_text(src, folder, o, kind="text", ext=".txt"):
    doc = open_pdf(src, o["pw"])
    body = "\n".join(doc[n].get_text(kind) for n in pages(doc, o["range"]))
    if kind == "html":
        body = f'<!doctype html><meta charset="utf-8">{body}'
    out_path(folder, src.stem + ext).write_text(body, "utf-8")


def to_image(src, folder, o):
    doc = open_pdf(src, o["pw"])
    for n in pages(doc, o["range"]):
        target = out_path(folder, f"{src.stem}_page{n + 1}.{o['image']}")
        doc[n].get_pixmap(dpi=200).pil_save(target)


def split(src, folder, o):
    doc, mode = open_pdf(src, o["pw"]), o["mode"]
    if mode == "Split: page range":
        groups = [pages(doc, o["range"])]
    elif mode in ("Split: odd pages", "Split: even pages"):
        groups = [list(range(0 if "odd" in mode else 1, doc.page_count, 2))]
    else:
        size = int(o["range"]) if o["range"].strip().isdecimal() else 0
        if size < 1:
            raise ValueError("pages per file must be a number, 1 or more")
        groups = [list(range(i, min(i + size, doc.page_count)))
                  for i in range(0, doc.page_count, size)]
    for i, group in enumerate(groups, 1):
        if group:
            save_pages(doc, group, out_path(folder, f"{src.stem}_part{i}.pdf"))


def compress(src, folder, o):
    doc = open_pdf(src, o["pw"])
    threshold, dpi, quality = LEVELS[o["level"]]
    doc.rewrite_images(dpi_threshold=threshold, dpi_target=dpi, quality=quality)
    doc.save(out_path(folder, src.stem + "_small.pdf"), garbage=4, deflate=True, clean=True)


def unlock(src, folder, o):
    doc = fitz.open(src)
    if not o["pw"] or not doc.authenticate(o["pw"]):
        raise ValueError("enter the file's correct password")
    doc.save(out_path(folder, src.stem + "_unlocked.pdf"), encryption=fitz.PDF_ENCRYPT_NONE)


def flatten(src, folder, o):
    doc = open_pdf(src, o["pw"])
    doc.bake()
    doc.save(out_path(folder, src.stem + "_flat.pdf"), garbage=3, deflate=True)


def merge(files, folder, o):
    result = fitz.open()
    with tempfile.TemporaryDirectory() as temp:
        for f in files:
            with open_pdf(to_pdf(f, Path(temp)), o["pw"]) as part:
                result.insert_pdf(part)
    lock = {}
    if o["pw"] and o["mode"] == "Merge and protect":
        lock = dict(encryption=fitz.PDF_ENCRYPT_AES_256, user_pw=o["pw"], owner_pw=o["pw"])
    elif o["mode"] == "Merge and protect":
        raise ValueError("enter a password")
    result.save(out_path(folder, f"{files[0].stem}_protected.pdf" if lock else "merged.pdf"), garbage=3, deflate=True, **lock)


def export_forms(files, folder, o):
    import openpyxl
    records = []
    for f in files:
        record = {"File": f.name}
        for page in open_pdf(f, o["pw"]):
            for w in page.widgets():
                record[w.field_name] = w.field_value
        records.append(record)
    names = list(dict.fromkeys(k for r in records for k in r))
    book = openpyxl.Workbook()
    book.active.append(names)
    for r in records:
        book.active.append([str(r.get(k, "")) for k in names])
    book.save(out_path(folder, "form_data.xlsx"))


def fill_forms(files, folder, o):
    """Excel row 1 = field names, each later row = one filled PDF, column A = file name."""
    import openpyxl
    rows = openpyxl.load_workbook(o["data"], data_only=True).active.iter_rows(values_only=True)
    names = next(rows)
    for row in rows:
        if not any(v is not None for v in row):
            continue
        values = {k: "" if v is None else str(v) for k, v in zip(names, row)}
        for template in files:
            doc = open_pdf(template, o["pw"])
            for page in doc:
                for w in page.widgets():
                    if w.field_name not in values or w.field_type_string == "RadioButton":
                        continue
                    v = values[w.field_name]
                    if w.field_type_string == "CheckBox":
                        yes = v.lower() in ("yes", "true", "1", "x", "on")
                        v = w.on_state() if yes else "Off"
                    w.field_value = v
                    w.update()
            safe = re.sub(r'[\\/:*?"<>|]', "_", str(row[0]))
            doc.save(out_path(folder, f"{safe}_{template.stem}.pdf"))


PER_FILE = {
    "Convert to PDF": lambda s, f, o: to_pdf(s, f),
    "PDF to Word": to_word, "PDF to Excel": to_excel, "PDF to PowerPoint": to_ppt,
    "PDF to HTML": lambda s, f, o: to_text(s, f, o, "html", ".html"),
    "PDF to Text": to_text, "PDF to Image": to_image,
    "Split: every N pages": split, "Split: page range": split,
    "Split: odd pages": split, "Split: even pages": split,
    "Compress": compress, "Unlock (password needed)": unlock, "Make non-editable": flatten,
}
BATCH = {"Merge": merge, "Merge and protect": merge,
         "Form data to Excel": export_forms, "Fill forms from Excel": fill_forms}


def job(pipe, files, o):
    """Runs in its own process. Reports (file number or None, error or "")."""
    folder = Path(o["folder"])
    try:
        folder.mkdir(parents=True, exist_ok=True)
        if o["mode"] in BATCH:
            BATCH[o["mode"]](files, folder, o)
            pipe.send((None, ""))
            return
    except Exception as e:
        pipe.send((None, str(e) or type(e).__name__))
        return
    for i, f in enumerate(files):
        try:
            PER_FILE[o["mode"]](f, folder, o)
            pipe.send((i, ""))
        except Exception as e:
            pipe.send((i, str(e) or type(e).__name__))
