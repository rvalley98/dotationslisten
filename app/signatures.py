"""Count the signed lines on the Tagegeld page by image analysis.

The vision model miscounts signatures, so this uses the printed layout instead: two columns
of five lines, each labelled "Ort, Datum, Unterschrift" below the line. Tesseract finds the
printed labels; a line counts as signed when there is ink just above its label. A label that
is crossed by a signature is often not found - its position is inferred from the even
spacing of the other labels.
"""

from __future__ import annotations

import csv
import io
import statistics

from PIL import Image

from . import config as C

ROWS = 5                 # signature lines per column in the template
INK_THRESHOLD = 140      # grey value below which a pixel counts as ink
SIGNED_FRACTION = 0.02   # share of ink pixels in the field above a label -> signed
# field above a label, relative to the page: x around the label centre, y above its top
FIELD_LEFT, FIELD_RIGHT = 0.17, 0.20
FIELD_TOP, FIELD_BOTTOM = 0.035, 0.004


def _label_tops(image: Image.Image) -> tuple[list[tuple[int, int]], list[tuple[int, int]]]:
    """(left column, right column): (x centre, top) of every "Datum" label in the lower half."""
    w, h = image.size
    from .pages import _tesseract
    out = _tesseract(image, "-l", "deu", "--psm", "11", "tsv")
    left, right = [], []
    for r in csv.DictReader(io.StringIO(out), delimiter="\t", quoting=csv.QUOTE_NONE):
        if "datum" not in (r.get("text") or "").lower():
            continue
        x, top, width = int(r["left"]), int(r["top"]), int(r["width"])
        if top < h * 0.5:
            continue
        cx = x + width // 2
        (left if cx < w / 2 else right).append((cx, top))
    return sorted(left, key=lambda p: p[1]), sorted(right, key=lambda p: p[1])


def _complete(col: list[tuple[int, int]], other: list[tuple[int, int]], step: float) -> list[tuple[int, int]]:
    """Fill in labels that were not found: gaps inside the column and missing first/last rows
    (the two columns are printed on the same rows)."""
    if not col:  # a whole column unreadable: do not guess
        return []
    out = [col[0]]
    for cx, top in col[1:]:
        while top - out[-1][1] > 1.5 * step:  # gap -> missing row(s) in between
            out.append((cx, round(out[-1][1] + step)))
        out.append((cx, top))
    if other:
        while len(out) < ROWS and out[0][1] - other[0][1] > step / 2:
            out.insert(0, (out[0][0], round(out[0][1] - step)))
        while len(out) < ROWS and other[-1][1] - out[-1][1] > step / 2:
            out.append((out[-1][0], round(out[-1][1] + step)))
    return out[:ROWS]


# --- Teilnehmerliste: one signature field per row ------------------------------------------

A4_WIDTH_IN = 210 / 25.4
LIST_ROWS = 20
LINE_FRACTION = 0.6      # a pixel row inside the signature column that is this dark is a grid line
CELL_INK = 0.01          # share of ink pixels inside a cell -> signed
CELL_EXTENT = 0.12       # ... spread over at least this share of the cell width (not just a stroke
                         # hanging in from the row above)


def _ink(image: Image.Image) -> Image.Image:
    """Ink as white: dark strokes plus coloured (e.g. blue ballpoint) strokes. The blur first
    removes the dotted grey shading of the printed table."""
    from PIL import ImageChops, ImageFilter
    rgb = image.convert("RGB").filter(ImageFilter.GaussianBlur(1.5))
    dark = rgb.convert("L").point(lambda v: 255 if v < 120 else 0)
    hsv = rgb.convert("HSV")
    colour = ImageChops.multiply(hsv.getchannel("S").point(lambda v: 255 if v > 60 else 0),
                                 hsv.getchannel("V").point(lambda v: 255 if v < 230 else 0))
    return ImageChops.lighter(dark, colour)


def _runs(profile: list[float], threshold: float) -> list[int]:
    """Centres of the runs of values >= threshold."""
    out, start = [], None
    for i, v in enumerate([*profile, 0.0]):
        if v >= threshold and start is None:
            start = i
        elif v < threshold and start is not None:
            out.append((start + i - 1) // 2)
            start = None
    return out


def _rows(lines: list[int]) -> list[int] | None:
    """The 21 evenly spaced lines of the 20 rows. The header row above them has about the same
    height (so its top line is a predecessor at roughly one step); below the table there may be
    printed footer text, so the first such run from the top is taken."""
    for start in range(1, len(lines) - LIST_ROWS):
        run = lines[start:start + LIST_ROWS + 1]
        steps = [b - a for a, b in zip(run, run[1:])]
        mid = statistics.median(steps)
        header = run[0] - lines[start - 1]
        if mid > 0 and all(abs(st - mid) <= 0.15 * mid for st in steps) and 0.7 * mid <= header <= 1.3 * mid:
            return run
    return None


def _deskew(image: Image.Image) -> Image.Image:
    """Straighten a slightly skewed scan (up to ±2°): the angle at which the printed horizontal
    lines are sharpest, i.e. the row profile varies most."""
    small = image.convert("L")
    small.thumbnail((800, 800))
    grid = small.point(lambda v: 255 if v < 170 else 0)

    def sharpness(angle: float) -> float:
        prof = list(grid.rotate(angle, resample=Image.BILINEAR).resize((1, grid.height), Image.BOX).getdata())
        mean = sum(prof) / len(prof)
        return sum((v - mean) ** 2 for v in prof)

    best = max((a / 10 for a in range(-20, 21)), key=sharpness)
    if abs(best) < 0.05:
        return image
    return image.convert("RGB").rotate(best, resample=Image.BICUBIC, fillcolor="white")


def list_signed(image: Image.Image) -> list[bool] | None:
    """For the 20 rows of a Teilnehmerliste: is the "Unterschrift" field signed? None if the
    table cannot be found. The signature column is the rightmost column of the table; its row
    lines are found inside that column, where they cross the whole width."""
    from PIL import ImageFilter
    width = round(A4_WIDTH_IN * C.SCAN_DPI)  # the pixel sizes below are for pages at SCAN_DPI
    if abs(image.width - width) > width * 0.03:
        image = image.resize((width, round(image.height * width / image.width)), Image.LANCZOS)
    image = _deskew(image)
    ink = _ink(image)
    w, h = ink.size
    # grid lines are printed thin and grey: found on a lighter threshold than the ink
    grid = image.convert("L").filter(ImageFilter.GaussianBlur(1)).point(lambda v: 255 if v < 170 else 0)
    # vertical table lines (widened against a slightly skewed scan) in the lower part of the page
    body = grid.crop((0, h // 4, w, h * 19 // 20)).filter(ImageFilter.MaxFilter(9))
    cols = [v / 255 for v in body.resize((w, 1), Image.BOX).getdata()]
    vlines = _runs(cols, 0.7)
    if not vlines:
        return None
    right = vlines[-1]  # the table's right border; the column's left line is the strongest one before it
    lo, hi = int(right - 0.35 * w), int(right - 0.12 * w)
    if lo < 0:
        return None
    left = max(range(lo, hi), key=lambda x: cols[x])
    if cols[left] < 0.7:
        return None
    x0, x1 = left + 8, right - 8
    column = ink.crop((x0, 0, x1, h))
    prof = [v / 255 for v in grid.crop((x0, 0, x1, h)).resize((1, h), Image.BOX).getdata()]
    lines = _rows(_runs(prof, LINE_FRACTION))
    if lines is None:
        return None
    out = []
    for a, b in zip(lines, lines[1:]):
        cell = column.crop((0, a + 6, column.width, b - 6))
        if cell.height <= 0:
            return None
        share = cell.histogram()[255] / (cell.width * cell.height)
        spread = sum(1 for v in cell.resize((cell.width, 1), Image.BOX).getdata() if v > 0) / cell.width
        out.append(share >= CELL_INK and spread >= CELL_EXTENT)
    return out


def apply_list_signed(result: dict, signed: list[bool] | None) -> None:
    """Tick "unterschrieben" in the recognised rows (filled from the top, like the paper)."""
    rows = (result.get("tables") or {}).get("teilnehmer") or []
    for i, row in enumerate(rows):
        row["unterschrieben"] = "ja" if signed and i < len(signed) and signed[i] else ""


# --- Tagegeld page --------------------------------------------------------------------------

def count(image: Image.Image) -> int | None:
    """Number of signed lines, or None if the signature block cannot be found."""
    grey = image.convert("L")
    w, h = grey.size
    left, right = _label_tops(grey)
    diffs = [b[1] - a[1] for col in (left, right) for a, b in zip(col, col[1:])]
    diffs = [d for d in diffs if d > h * 0.02]
    if not diffs:
        return None
    base = min(diffs)
    step = statistics.median(d for d in diffs if d < 1.5 * base)
    ink = grey.point(lambda v: 255 if v < INK_THRESHOLD else 0)
    signed = 0
    for col, other in ((left, right), (right, left)):
        for cx, top in _complete(col, other, step):
            box = (max(0, cx - int(w * FIELD_LEFT)), max(0, top - int(h * FIELD_TOP)),
                   min(w, cx + int(w * FIELD_RIGHT)), max(0, top - int(h * FIELD_BOTTOM)))
            area = (box[2] - box[0]) * (box[3] - box[1])
            if area and ink.crop(box).histogram()[255] / area > SIGNED_FRACTION:
                signed += 1
    return signed
