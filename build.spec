# Tells PyInstaller what goes into the app, and what stays out to keep it small.
from pathlib import Path
import tkinterdnd2

dnd = Path(tkinterdnd2.__file__).parent / "tkdnd" / "win-x64"
a = Analysis(
    ["app.py"],
    datas=[("icon.ico", "."), (str(dnd), "tkinterdnd2/tkdnd/win-x64")],
    hiddenimports=["pdftoolbox", "light_word", "win32com.client"],
    excludes=[
        # replaced by light_word.py
        "numpy", "cv2",
        # optional extras these libraries never need here
        "pymupdf.layout", "pymupdf4llm", "onnxruntime", "networkx", "fire", "pandas",
        "PIL._avif", "PIL._webp", "PIL._imagingft", "PIL._imagingcms", "PIL._imagingtk", "PIL.ImageQt",
        "lxml.html", "lxml.isoschematron", "lxml.objectify", "psutil", "yaml", "setuptools", "pkg_resources",
        "win32ui", "Pythonwin", "ssl", "_ssl", "_hashlib", "sqlite3", "unittest", "pydoc", "test",
    ],
)


def needed(entry):
    path = entry[0].replace("\\", "/")
    if path.startswith(("pymupdf/layout/", "pymupdf/mupdf-devel/")):
        return False  # AI models and C++ headers this app never uses, 57 MB
    if path.startswith(("_tcl_data/", "_tk_data/", "tcl8/")):
        return not {"tzdata", "msgs", "demos", "images"} & set(path.split("/"))
    return True


a.datas = [d for d in a.datas if needed(d)]
a.binaries = [b for b in a.binaries if needed(b)]
exe = EXE(PYZ(a.pure), a.scripts, exclude_binaries=True, name="PDF Toolbox",
          icon="icon.ico", version="version.txt", console=False, upx=False)
coll = COLLECT(exe, a.binaries, a.datas, name="PDF Toolbox", upx=False)
