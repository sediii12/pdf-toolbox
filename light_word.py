"""Lets pdf2docx (PDF to Word) run without OpenCV and NumPy, which add about 175 MB.

pdf2docx uses them for two small jobs: finding drawings on a page and rotating
pictures. Both are done here with Pillow and plain Python instead.
"""
import io, re, sys, types

from PIL import Image


def split_profile(flags, gap):
    """Group the marked positions, joining groups closer than `gap`."""
    marks = [i for i, on in enumerate(flags) if on]
    if not marks:
        return []
    groups, start = [], marks[0]
    for a, b in zip(marks, marks[1:]):
        if b - a > gap:
            groups.append((start, a + 1))
            start = b
    return groups + [(start, marks[-1] + 1)]


def outer_boxes(img, dx, dy, x0=0, y0=0):
    """Split the page into separate drawings by looking for blank strips."""
    found = []
    for top, bottom in split_profile(img.getprojection()[1], dy):
        strip = img.crop((0, top, img.width, bottom))
        columns = split_profile(strip.getprojection()[0], dx)
        for left, right in columns:
            if len(columns) == 1:
                found.append((x0 + left, y0 + top, x0 + right, y0 + bottom))
            else:
                part = strip.crop((left, 0, right, strip.height))
                found += outer_boxes(part, dx, dy, x0 + left, y0 + top)
    return found


def shapes(img):
    """Yield (depth, box): 0 = outline, 1 = hole in it, 2 = shape in the hole."""
    width, height = img.width + 2, img.height + 2  # add a blank border
    padded = Image.new("L", (width, height))
    padded.paste(img, (1, 1))
    data = padded.tobytes()
    parent, box, ink, left_of = [], [], [], []

    def root(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    above = []
    for y in range(height):
        row, first = [], 0
        for m in re.finditer(rb"\xff+|\x00+", data[y * width:(y + 1) * width]):
            a, b, i = m.start(), m.end(), len(parent)
            parent.append(i)
            ink.append(m.group()[0] == 255)
            box.append([a, y, b, y + 1])
            left_of.append(row[-1][2] if row else None)
            row.append((a, b, i))
            reach = 1 if ink[i] else 0  # ink also joins diagonally
            while first < len(above) and above[first][1] + 1 <= a:
                first += 1
            for c, d, j in above[first:]:
                if c >= b + reach:
                    break
                if ink[j] == ink[i] and d + reach > a:
                    p, q = sorted((root(i), root(j)))
                    if p != q:
                        parent[q] = p  # keep the topmost run as the root
                        u, v = box[p], box[q]
                        box[p] = [min(u[0], v[0]), u[1], max(u[2], v[2]), max(u[3], v[3])]
        above = row

    depth = {}
    for i in range(len(parent)):
        if parent[i] == i:
            depth[i] = -1 if left_of[i] is None else depth[root(left_of[i])] + 1
            grow = 0 if ink[i] else 1  # a hole is measured to the ink around it
            a, b, c, d = box[i]
            if depth[i] >= 0:
                yield depth[i], (a - 1 - grow, b - 1 - grow, c - 1 + grow, d - 1 + grow)


def inner_boxes(img, box, min_w, min_h):
    def inside(a, b):
        return b[0] >= a[0] and b[1] >= a[1] and b[2] <= a[2] and b[3] <= a[3]

    x, y = box[:2]
    levels = {1: [], 2: []}
    for depth, (a, b, c, d) in shapes(img.crop(box)):
        if depth in levels and c - a >= min_w and d - b >= min_h:
            levels[depth].append((a + x, b + y, c + x, d + y))
    nested = [b for a in levels[1] for b in levels[1] if a != b and inside(a, b)]
    return nested + [b for b in levels[2] if not any(inside(a, b) for a in nested)]


def detect_svg_contours(self, min_svg_gap_dx, min_svg_gap_dy, min_w, min_h):
    pixmap = self.clip_page_to_pixmap(rm_image=True, zoom=1.0)
    gray = Image.open(io.BytesIO(pixmap.tobytes())).convert("RGB").convert("L")
    img = gray.point([255] * 254 + [0, 0])
    return [(box, inner_boxes(img, box, min_w, min_h))
            for box in outer_boxes(img, min_svg_gap_dx, min_svg_gap_dy)]


def rotate_image(pixmap, rotation):
    img, out = Image.open(io.BytesIO(pixmap.tobytes())), io.BytesIO()
    img.rotate(rotation, expand=True).save(out, "PNG")
    return out.getvalue()


def load_converter():
    """Import pdf2docx with stand-ins for the two libraries, then patch it."""
    names = [n for n in ("numpy", "cv2") if n not in sys.modules]
    for name in names:
        sys.modules[name] = types.ModuleType(name)
        sys.modules[name].array = object
    try:
        from pdf2docx import Converter
        from pdf2docx.image.ImagesExtractor import ImagesExtractor
    finally:
        for name in names:
            del sys.modules[name]
    ImagesExtractor.detect_svg_contours = detect_svg_contours
    ImagesExtractor._rotate_image = staticmethod(rotate_image)
    return Converter
