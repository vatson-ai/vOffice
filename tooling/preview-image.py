"""Preview pictures for the README, the docs and examples/files (Pillow).

  python3 tooling/preview-image.py frame <slide|sheet|page> <max width> <png>...
      In place: crops a printed sheet or page to its content, scales it down
      to at most <max width> pixels, draws a thin grey border and reduces it
      to a 256-colour palette. A slide keeps its whole frame.
  python3 tooling/preview-image.py strip <out.png> <height> <png>[@<ratio>]...
      Puts the pictures side by side at the same height on a light grey
      backdrop that reads on light and dark pages. With @<ratio> (width over
      height), only the top of that picture is shown, cut to that ratio.

Called by tooling/examples.mjs and tooling/samples.mjs.
"""

import sys

from PIL import Image, ImageChops, ImageDraw

BORDER = (208, 215, 222)
BACKDROP = (238, 241, 245)


def content_rows(im):
    """Per pixel row: True when it has anything darker than near-white."""
    grey = im.convert("L").point(lambda v: 255 if v < 245 else 0)
    return [bool(v) for v in grey.getprojection()[1]]


def trim_page(im, mode):
    """The content of a printed page: white margins cut, and on a document
    page the footer (and header) dropped when a wide empty band sets it apart."""
    box = ImageChops.difference(im, Image.new("RGB", im.size, "white")).getbbox()
    if not box:
        return im
    pad = round(im.width * 0.03)
    if mode == "page":
        rows = content_rows(im)
        h = len(rows)
        gap_min = round(h * 0.06)
        # Runs of content rows.
        runs, start = [], None
        for y, has in enumerate(rows + [False]):
            if has and start is None:
                start = y
            elif not has and start is not None:
                runs.append((start, y))
                start = None
        if len(runs) > 1:
            top, bottom = runs[0][0], runs[-1][1]
            last = runs[-1]
            if last[0] > h * 0.88 and last[0] - runs[-2][1] > gap_min:
                bottom = runs[-2][1]
            first = runs[0]
            if first[1] < h * 0.12 and runs[1][0] - first[1] > gap_min:
                top = runs[1][0]
            box = (box[0], top, box[2], bottom)
    return im.crop((max(0, box[0] - pad), max(0, box[1] - pad), min(im.width, box[2] + pad), min(im.height, box[3] + pad)))


def bordered(im):
    out = im.copy()
    ImageDraw.Draw(out).rectangle((0, 0, out.width - 1, out.height - 1), outline=BORDER, width=max(1, round(out.width / 1400)))
    return out


def save(im, path):
    im.convert("RGB").quantize(colors=256, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE).save(path, optimize=True)


def frame(mode, max_width, paths):
    for p in paths:
        im = Image.open(p).convert("RGB")
        if mode != "slide":
            im = trim_page(im, mode)
        if im.width > max_width:
            im = im.resize((max_width, round(im.height * max_width / im.width)), Image.Resampling.LANCZOS)
        save(bordered(im), p)


def strip(out, height, paths):
    ims = []
    for arg in paths:
        p, _, ratio = arg.partition("@")
        im = Image.open(p).convert("RGB")
        if ratio:
            im = im.crop((0, 0, im.width, min(im.height, round(im.width / float(ratio)))))
        ims.append(im.resize((round(im.width * height / im.height), height), Image.Resampling.LANCZOS))
    gap = round(height * 0.06)
    width = sum(i.width for i in ims) + gap * (len(ims) + 1)
    canvas = Image.new("RGB", (width, height + 2 * gap), BACKDROP)
    x = gap
    for im in ims:
        canvas.paste(bordered(im), (x, gap))
        x += im.width + gap
    save(canvas, out)


if __name__ == "__main__":
    cmd = sys.argv[1]
    if cmd == "frame":
        frame(sys.argv[2], int(sys.argv[3]), sys.argv[4:])
    elif cmd == "strip":
        strip(sys.argv[2], int(sys.argv[3]), sys.argv[4:])
    else:
        sys.exit(f"unknown command {cmd}")
