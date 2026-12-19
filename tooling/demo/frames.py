"""Draws the demo frames from the scenes record.mjs captured.

Usage: python3 tooling/demo/frames.py <scenes.json> <frames dir>
Writes frame PNGs and list.txt (an ffmpeg concat list with durations).
Only draws what is in scenes.json: the commands that ran and their output.
"""

import json
import os
import sys

from PIL import Image, ImageChops, ImageDraw, ImageFont

W, H = 1100, 600
PAD = 28
BG = (24, 26, 31)
BAR = (40, 43, 50)
FG = (220, 223, 228)
DIM = (140, 146, 156)
PROMPT = (110, 190, 140)
ACCENT = (120, 170, 230)
LINE_H = 22
TYPE_STEP = 6  # characters per typing frame

FONTS = [
    "/System/Library/Fonts/Menlo.ttc",
    "/System/Library/Fonts/SFNSMono.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
]


def load_font(size):
    for path in FONTS:
        if os.path.exists(path):
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


FONT = load_font(15)
SMALL = load_font(13)


def window(title):
    image = Image.new("RGB", (W, H), BG)
    draw = ImageDraw.Draw(image)
    draw.rectangle([0, 0, W, 34], fill=BAR)
    for i, colour in enumerate([(237, 106, 94), (245, 191, 79), (98, 197, 84)]):
        draw.ellipse([14 + i * 20, 11, 26 + i * 20, 23], fill=colour)
    draw.text((W // 2, 17), title, font=SMALL, fill=DIM, anchor="mm")
    return image, draw


def colour_for(line):
    stripped = line.strip()
    if stripped.startswith("tool"):
        return ACCENT
    if stripped.startswith(("✔", "Added", "import", "export")):
        return FG
    return DIM


def main():
    scenes_file, out_dir = sys.argv[1], sys.argv[2]
    data = json.load(open(scenes_file, encoding="utf-8"))
    os.makedirs(out_dir, exist_ok=True)
    frames = []

    def save(image, seconds):
        path = os.path.join(out_dir, "f%04d.png" % len(frames))
        image.save(path)
        frames.append((path, seconds))

    history = []  # (text, colour) already on screen
    max_lines = (H - 34 - 2 * PAD) // LINE_H

    def draw_history(draw, lines):
        visible = lines[-max_lines:]
        for row, (text, colour) in enumerate(visible):
            draw.text((PAD, 34 + PAD + row * LINE_H), text, font=FONT, fill=colour)

    for scene in data["scenes"]:
        cmd = scene["cmd"]
        note = scene.get("note")
        if note:
            history.append(("# " + note, DIM))
        # type the command
        for end in list(range(0, len(cmd), TYPE_STEP)) + [len(cmd)]:
            image, draw = window("my-agent")
            draw_history(draw, history + [("$ " + cmd[:end] + "▌", PROMPT)])
            save(image, 0.05)
        history.append(("$ " + cmd, PROMPT))
        for line in scene["out"]:
            history.append((line, colour_for(line)))
        image, draw = window("my-agent")
        draw_history(draw, history)
        save(image, 2.2)
        history.append(("", FG))

    # the file the agent made, one frame per printed page, rendered by LibreOffice
    area_w, area_h = W - 2 * PAD, H - 34 - 2 * PAD
    for number, path in enumerate(data["renders"], start=1):
        render = Image.open(path).convert("RGB")
        ink = ImageChops.difference(render, Image.new("RGB", render.size, (255, 255, 255))).getbbox()
        if ink:
            margin = 24
            render = render.crop((max(ink[0] - margin, 0), max(ink[1] - margin, 0),
                                  min(ink[2] + margin, render.width), min(ink[3] + margin, render.height)))
        scale = min(area_w / render.width, area_h / render.height, 2.0)
        size = (int(render.width * scale), int(render.height * scale))
        page = render.resize(size, Image.LANCZOS)
        title = "%s, page %d of %d (rendered with LibreOffice)" % (data["title"], number, len(data["renders"]))
        image, draw = window(title)
        image.paste(page, ((W - size[0]) // 2, 34 + PAD + (area_h - size[1]) // 2))
        save(image, 3.5)

    with open(os.path.join(out_dir, "list.txt"), "w", encoding="utf-8") as handle:
        for path, seconds in frames:
            handle.write("file '%s'\nduration %s\n" % (path, seconds))
        handle.write("file '%s'\n" % frames[-1][0])  # concat needs the last frame twice
    print("frames: %d" % len(frames))


main()
