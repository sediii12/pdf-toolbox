"""Runs every tool on small made-up files. Usage: python tests/test_tools.py

Word, Excel and PowerPoint input isn't covered, because it needs Microsoft Office.
"""
import sys, tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))
import openpyxl
import pymupdf
from PIL import Image

import pdftoolbox


class Pipe:
    def __init__(self):
        self.sent = []

    def send(self, item):
        self.sent.append(item)


def make_samples(folder):
    Image.effect_noise((600, 400), 60).convert("RGB").save(folder / "photo.jpg")
    doc = pymupdf.open()
    for i in range(5):
        page = doc.new_page()
        page.insert_text((72, 72), f"Page {i + 1}", fontsize=20)
        for row in range(3):
            for col in range(3):
                cell = pymupdf.Rect(72 + col * 90, 120 + row * 30, 162 + col * 90, 150 + row * 30)
                page.draw_rect(cell)
                page.insert_text(cell.tl + (5, 20), f"r{row}c{col}")
    doc[0].insert_image((72, 500, 300, 650), filename=str(folder / "photo.jpg"))
    doc[1].insert_image((72, 500, 300, 650), filename=str(folder / "photo.jpg"), rotate=90)
    doc.save(folder / "a.pdf")
    doc.save(folder / "locked.pdf", encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="x", owner_pw="x")
    form = pymupdf.open()
    field = pymupdf.Widget()
    field.field_name, field.field_type = "Name", pymupdf.PDF_WIDGET_TYPE_TEXT
    field.rect, field.field_value = pymupdf.Rect(72, 72, 300, 100), "Ana"
    form.new_page().add_widget(field)
    form.save(folder / "form.pdf")
    book = openpyxl.Workbook()
    for row in (["File", "Name"], ["one", "Ben"], ["two", "Cy"]):
        book.active.append(row)
    book.save(folder / "data.xlsx")
    (folder / "notes.txt").write_text("hello\n" * 80)
    (folder / "page.html").write_text("<h1>Hi</h1><p>there</p>")


def main():
    # action, input files, options, files it should make (None: it should fail)
    cases = [
        ("Convert to PDF", ["photo.jpg", "notes.txt", "page.html"], {}, 3),
        ("PDF to Word", ["a.pdf"], {}, 1), ("PDF to Word", ["locked.pdf"], {"pw": "x"}, 1),
        ("PDF to Word", ["locked.pdf"], {}, None),
        ("PDF to Excel", ["a.pdf"], {}, 1), ("PDF to PowerPoint", ["a.pdf"], {}, 1),
        ("PDF to HTML", ["a.pdf"], {}, 1), ("PDF to Text", ["a.pdf"], {}, 1),
        *(("PDF to Image", ["a.pdf"], {"image": kind, "range": "1-2"}, 2)
          for kind in ("png", "jpg", "bmp", "gif", "tiff")),
        ("Split: every N pages", ["a.pdf"], {"range": "2"}, 3),
        ("Split: page range", ["a.pdf"], {"range": "2-3,5"}, 1),
        ("Split: page range", ["a.pdf"], {"range": "9"}, None),
        ("Split: page range", ["a.pdf"], {"range": "x"}, None),
        ("Split: odd pages", ["a.pdf"], {}, 1), ("Split: even pages", ["a.pdf"], {}, 1),
        ("Compress", ["a.pdf"], {}, 1), ("Make non-editable", ["form.pdf"], {}, 1),
        ("Unlock (password needed)", ["locked.pdf"], {"pw": "x"}, 1),
        ("Unlock (password needed)", ["locked.pdf"], {"pw": "wrong"}, None),
        ("Merge", ["a.pdf", "photo.jpg", "notes.txt"], {}, 1),
        ("Merge and protect", ["a.pdf"], {"pw": "z"}, 1),
        ("Fill forms from Excel", ["form.pdf"], {}, 2), ("Form data to Excel", ["form.pdf"], {}, 1),
    ]
    failed = 0
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as temp:
        temp = Path(temp)
        make_samples(temp)
        for n, (mode, files, extra, expected) in enumerate(cases):
            out, pipe = temp / f"out{n}", Pipe()
            options = {"folder": str(out), "pw": "", "range": "", "image": "png", "level": "High",
                       "data": str(temp / "data.xlsx"), "mode": mode, **extra}
            pdftoolbox.job(pipe, [temp / f for f in files], options)
            errors, made = [e for _, e in pipe.sent if e], len(list(out.iterdir()))
            good = bool(errors) if expected is None else not errors and made == expected
            failed += not good
            print("ok  " if good else "FAIL", mode, extra or "", "" if good else (made, errors), file=REPORT, flush=True)
    print(f"{len(cases) - failed} of {len(cases)} passed", file=REPORT, flush=True)
    return failed


if __name__ == "__main__":
    REPORT = open(sys.argv[1], "w") if sys.argv[1:] else sys.stdout
    if sys.stdout is None:
        sys.stdout = sys.stderr = REPORT
    sys.exit(bool(main()))
