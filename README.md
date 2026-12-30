# PDF Toolbox

A small Windows app for everyday PDF jobs. It runs entirely on your PC, so your documents are never uploaded.

![PDF Toolbox with six files ready to merge](docs/light.png)

## Download

Get **PDFToolbox-Setup-1.3.exe** from the [latest release](https://github.com/sediii12/pdf-toolbox/releases/latest) and run it. It needs 64-bit Windows 10 or 11 and about 80 MB of disk space. You don't need admin rights.

The installer isn't signed, so Windows may show a SmartScreen warning. Choose **More info**, then **Run anyway**.

## What it does

| Tool | Result |
| --- | --- |
| Convert to PDF | From Word, Excel, PowerPoint, images, HTML or text |
| PDF to Word, Excel, PowerPoint, image, text or HTML | Pick the format from the dropdown |
| Merge | Joins PDFs, images and documents in the order you drag them |
| Split | Every N pages, a page range, odd pages or even pages |
| Compress | Shrinks the pictures inside a PDF |
| Protect and Unlock | Adds a password, or removes one you know |
| Make non-editable | Turns form fields and notes into plain page content |
| Fill forms | Makes one filled PDF for each row of an Excel sheet |
| Form data to Excel | Collects the answers from filled forms into one table |

Your originals are never changed. Results are saved as new files.

<img src="docs/dark.png" alt="The same window in dark mode" width="620"> <img src="docs/dropdown.png" alt="The PDF to dropdown, open" width="272">

## What it can't do

- Converting Word, Excel and PowerPoint files needs Microsoft Office installed.
- Scanned pages are pictures. There is no text recognition, so their words can't be edited.
- PDF to PowerPoint puts a picture of each page on a slide.

## Shortcuts

| Keys | Action |
| --- | --- |
| Ctrl+O | Add files |
| Ctrl+Enter | Start |
| Delete | Remove the selected file |
| Alt+Up, Alt+Down | Move the selected file |
| Ctrl+D | Switch between light and dark |

## Run it from source

You need Python 3.10 or newer.

```powershell
git clone https://github.com/sediii12/pdf-toolbox
cd pdf-toolbox
py -m pip install -r requirements.txt
py app.py
```

To build the installer, install [Inno Setup](https://jrsoftware.org/isdl.php) and double-click `build.bat`. To check every tool, run `py tests/test_tools.py`.

| File | What's in it |
| --- | --- |
| `app.py` | The window. Colors are at the top. |
| `pdftoolbox.py` | The conversions. They run in their own process, so memory is freed after each job. |
| `light_word.py` | Replaces OpenCV and NumPy for PDF to Word, which keeps the app about 175 MB smaller. |
| `build.spec`, `installer.iss` | What goes into the app and the installer |

## License

[AGPL-3.0](LICENSE), because the app is built on [PyMuPDF](https://github.com/pymupdf/PyMuPDF). It also uses pdf2docx, python-docx, openpyxl, python-pptx, Pillow and tkinterdnd2.
