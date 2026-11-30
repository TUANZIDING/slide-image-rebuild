"""Prepare a reviewable manifest, then reconstruct slide images as a PowerPoint."""
import argparse
from io import BytesIO
import json
import os
from pathlib import Path
import re
import subprocess
from tempfile import TemporaryDirectory

import numpy as np
from PIL import Image, ImageFont, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


def natural_key(path):
    return [int(part) if part.isdigit() else part.casefold()
            for part in re.split(r'(\d+)', path.name)]


def read_image(path):
    with Image.open(path) as source:
        rgba = ImageOps.exif_transpose(source).convert("RGBA")
        canvas = Image.new("RGB", rgba.size, "white")
        canvas.paste(rgba, mask=rgba.getchannel("A"))
        return canvas


def prepare(args):
    images = sorted((p for p in args.folder.iterdir() if p.is_file()
                     and p.suffix.lower() in {".jpg", ".jpeg", ".png", ".webp"}),
                    key=lambda p: (natural_key(p), p.name))
    if not images:
        raise ValueError("No slide images in the input directory")
    pages = []
    with TemporaryDirectory() as tmp:
        binary = Path(tmp) / "recognize"
        normalized = Path(tmp) / "source.png"
        if not args.manual:
            subprocess.run(["swiftc", str(Path(__file__).with_name("recognize.swift")),
                            "-o", str(binary)], check=True)
        for path in images:
            image = read_image(path)
            rows = []
            if not args.manual:
                image.save(normalized)
                rows = json.loads(subprocess.check_output([binary, normalized, args.languages]))
                for row in rows:
                    row["box"] = [round(value * length) for value, length in
                                  zip(row["box"], image.size * 2)]
            pages.append(dict(file=os.path.relpath(path.resolve(), args.manifest.parent.resolve()),
                              size=list(image.size), rows=rows, regions=[]))
    write_new(args.manifest, json.dumps({"pages": pages}, ensure_ascii=False,
                                        indent=2).encode("utf-8"))


def write_new(path, data):
    # Publish a complete file without replacing an existing deliverable.
    path.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=path.parent) as tmp:
        staged = Path(tmp) / "complete"
        staged.write_bytes(data)
        os.link(staged, path)


def bounds(item, size):
    x, y, w, h = map(round, item["box"])
    right, bottom = min(size[0], x + w), min(size[1], y + h)
    left, top = max(0, x), max(0, y)
    if left >= right or top >= bottom:
        raise ValueError(f"Empty or off-page box: {item['box']}")
    return left, top, right, bottom


def recover_text(source, cleaned, row):
    """Estimate background from opposite edges and measure contrasting ink."""
    height, width = source.shape[:2]
    l, t, r, b = bounds(row, (width, height))
    pad = max(1, round((b - t) * .08))
    x, y = max(0, l-pad), max(0, t-pad)
    end_x, end_y = min(width, r+pad), min(height, b+pad)
    patch = source[y:end_y, x:end_x].astype(float)
    ph, pw = patch.shape[:2]
    fy = np.linspace(0, 1, ph)[:, None, None]
    fx = np.linspace(0, 1, pw)[None, :, None]
    vertical = patch[:1] * (1-fy) + patch[-1:] * fy
    horizontal = patch[:, :1] * (1-fx) + patch[:, -1:] * fx
    dv = abs(patch[0] - patch[-1]).mean(axis=1)[None, :]
    dh = abs(patch[:, 0] - patch[:, -1]).mean(axis=1)[:, None]
    weights = ((dh+5) / (dv+5))[:, :, None] ** 2
    background = (vertical * weights + horizontal) / (1+weights)
    if "background" in row:
        background = np.broadcast_to(row["background"], patch.shape)
    contrast = abs(patch-background).max(axis=2)
    inside = contrast[t-y:b-y, l-x:r-x]
    ys, xs = np.where(inside > max(12, np.percentile(inside, 94)*.44))
    if len(xs) == 0:
        raise ValueError(f"Cannot locate ink for {row['text']!r}; review box/background")
    ink = patch[t-y+ys, l-x+xs]
    strongest = inside[ys, xs] >= np.percentile(inside[ys, xs], 65)
    color = np.median(ink[strongest], axis=0).astype(int)
    area = cleaned[y:end_y, x:end_x]
    np.copyto(area, background.astype(np.uint8), where=(contrast > 4)[:, :, None])
    xmin, xmax = np.percentile(xs, [.2, 99.8])
    ymin, ymax = np.percentile(ys, [.4, 99.6])
    return (l+xmin, t+ymin, xmax-xmin+1, ymax-ymin+1), row.get("color", color)


def png(pixels):
    stream = BytesIO()
    Image.fromarray(pixels).save(stream, format="PNG")
    stream.seek(0)
    return stream


def add_label(slide, row, ink_box, color, font, family, position, scale):
    x, y, w, h = ink_box
    text = row["text"]
    l, t, r, b = font.getbbox(text)
    by_width = w * 128 / max(1, r-l)
    by_height = h * 128 / max(1, b-t)
    size = np.clip(by_height, .8*by_width, 1.15*by_width)
    size = max(1, float(row.get("font_px", size)))
    bw, bh = w+.35*size, 1.5*size
    shape = slide.shapes.add_textbox(*position((x+(w-bw)/2, y+(h-bh)/2, bw, bh)))
    shape.name = text[:70]
    frame = shape.text_frame
    frame.word_wrap = False
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    paragraph = frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.CENTER
    run = paragraph.add_run()
    run.text = text
    run.font.name = family
    run.font.bold = row.get("bold", False)
    run.font.size = Pt(max(1, size * scale / 12700))
    run.font.color.rgb = RGBColor(*map(int, color))
    props = run._r.get_or_add_rPr()
    ea = OxmlElement("a:ea")
    ea.set("typeface", family)
    props.append(ea)
    spacing = (w-(r-l)*size/128) / max(1, len(text)-1)
    props.set("spc", str(int(np.clip(round(100*spacing*scale/12700), -400000, 400000))))
    return shape


def build(args):
    pages = json.loads(args.manifest.read_text(encoding="utf-8"))["pages"]
    if not pages:
        raise ValueError("Manifest contains no pages")
    font = ImageFont.truetype(str(args.font), 128, index=args.font_index)
    family = args.family or font.getname()[0]
    deck = Presentation()
    deck.slide_width = Inches(13.3333)
    sw, sh = pages[0]["size"]
    deck.slide_height = round(deck.slide_width * sh / sw)
    for page in pages:
        image = read_image(args.manifest.parent / page["file"])
        if list(image.size) != page["size"]:
            raise ValueError(f"Source dimensions changed: {page['file']}")
        w, h = image.size
        source = np.array(image)
        clean = source.copy()
        labels = [(row, *recover_text(source, clean, row)) for row in page["rows"]]
        base = clean.copy()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        scale = min(deck.slide_width/w, deck.slide_height/h)
        def position(box):
            x, y, bw, bh = box
            return (round((deck.slide_width-w*scale)/2+x*scale),
                    round((deck.slide_height-h*scale)/2+y*scale),
                    max(1, round(bw*scale)), max(1, round(bh*scale)))
        cards = []
        for region in page["regions"]:
            l, t, r, b = bounds(region, image.size)
            if any(l < pr and r > pl and t < pb and b > pt
                   for (pl, pt, pr, pb), _, _ in cards):
                raise ValueError(f"Overlapping component: {region['name']}")
            edges = np.concatenate([clean[t, l:r], clean[b-1, l:r],
                                    clean[t:b, l], clean[t:b, r-1]])
            base[t:b, l:r] = region.get("background", np.median(edges, axis=0))
            cards.append(((l, t, r, b), region, []))
        slide.shapes.add_picture(png(base), *position((0, 0, w, h))).name = "Background"
        for (l, t, r, b), region, items in cards:
            picture = slide.shapes.add_picture(png(clean[t:b, l:r]), *position((l,t,r-l,b-t)))
            picture.name = region["name"]
            items.append(picture)
        for row, box, color in labels:
            shape = add_label(slide, row, box, color, font, family, position, scale)
            x, y, bw, bh = box
            for (l, t, r, b), _, items in cards:
                if l <= x and t <= y and x+bw <= r and y+bh <= b:
                    items.append(shape)
                    break
        for _, region, items in cards:
            if len(items) > 1:
                tree = slide.shapes._spTree
                index = tree.index(items[0]._element)
                group = slide.shapes.add_group_shape(items)
                group.name = region["name"]
                tree.insert(index, group._element)
    output = BytesIO()
    deck.save(output)
    write_new(args.output, output.getvalue())


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    scan = commands.add_parser("prepare")
    scan.add_argument("folder", type=Path)
    scan.add_argument("manifest", type=Path)
    scan.add_argument("--manual", action="store_true", help="Create an empty layout for external OCR or transcription")
    scan.add_argument("--languages", default="zh-Hans,en-US")
    scan.set_defaults(action=prepare)
    export = commands.add_parser("build")
    export.add_argument("manifest", type=Path)
    export.add_argument("output", type=Path)
    export.add_argument("--font", required=True, type=Path, help="Installed font file covering the source text")
    export.add_argument("--font-index", default=0, type=int)
    export.add_argument("--family", help="PowerPoint font family; defaults to the font file's family")
    export.set_defaults(action=build)
    args = parser.parse_args()
    args.action(args)


if __name__ == "__main__":
    main()
