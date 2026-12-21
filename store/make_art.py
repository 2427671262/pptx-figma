"""Draws the Figma Community icon (128x128) and cover (1920x1080, the size Figma recommends).

Usage: python store/make_art.py        (needs Pillow; run from the repository root)
The cover shows two slides of the public sample deck: PowerPoint's render on
the left, this plugin's output on the right.
"""
import os
from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
FONTS = 'C:/Windows/Fonts/'
S = 4  # supersampling

BG = (17, 20, 28)
PANEL = (28, 33, 45)
INK = (245, 247, 250)
MUTED = (154, 163, 178)
WARM = (255, 138, 76)    # the slide side
COOL = (112, 134, 255)   # the canvas side
LINE = (52, 60, 78)


def font(size, bold=False):
    for name in (['seguisb.ttf', 'segoeuib.ttf', 'arialbd.ttf'] if bold else ['segoeui.ttf', 'arial.ttf']):
        path = FONTS + name
        if os.path.exists(path):
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def arrow(d, x0, x1, y, color, width, head):
    """Horizontal arrow from x0 to x1 (either direction)."""
    sign = 1 if x1 > x0 else -1
    d.line([(x0, y), (x1 - sign * head * 0.6, y)], fill=color, width=width)
    d.polygon([(x1, y), (x1 - sign * head, y - head * 0.62), (x1 - sign * head, y + head * 0.62)], fill=color)


def icon():
    n = 128 * S
    im = Image.new('RGB', (n, n), BG)
    d = ImageDraw.Draw(im)
    u = n / 128
    # back sheet: a slide
    d.rounded_rectangle([14 * u, 22 * u, 86 * u, 70 * u], radius=7 * u, fill=WARM)
    d.rounded_rectangle([24 * u, 32 * u, 60 * u, 38 * u], radius=3 * u, fill=(255, 255, 255))
    d.rounded_rectangle([24 * u, 44 * u, 48 * u, 48 * u], radius=2 * u, fill=(255, 214, 190))
    # front sheet: a frame with layers
    d.rounded_rectangle([40 * u, 56 * u, 116 * u, 108 * u], radius=7 * u, fill=BG)
    d.rounded_rectangle([44 * u, 60 * u, 112 * u, 104 * u], radius=5 * u, fill=COOL)
    d.ellipse([52 * u, 68 * u, 70 * u, 86 * u], fill=(255, 255, 255))
    d.rounded_rectangle([76 * u, 70 * u, 104 * u, 75 * u], radius=2.5 * u, fill=(255, 255, 255))
    d.rounded_rectangle([76 * u, 80 * u, 96 * u, 84 * u], radius=2 * u, fill=(206, 214, 255))
    d.rounded_rectangle([52 * u, 92 * u, 104 * u, 96 * u], radius=2 * u, fill=(206, 214, 255))
    # the two-way arrows
    arrow(d, 94 * u, 118 * u, 30 * u, INK, int(4 * u), 9 * u)
    arrow(d, 118 * u, 94 * u, 44 * u, MUTED, int(4 * u), 9 * u)
    im.resize((128, 128), Image.LANCZOS).save(os.path.join(HERE, 'icon-128.png'))


def card(im, d, box, picture, label, accent):
    x0, y0, x1, y1 = box
    d.rounded_rectangle(box, radius=22 * S, fill=PANEL, outline=LINE, width=2 * S)
    pad = 22 * S
    head = 54 * S
    d.ellipse([x0 + pad, y0 + 20 * S, x0 + pad + 16 * S, y0 + 36 * S], fill=accent)
    d.text((x0 + pad + 28 * S, y0 + 13 * S), label, font=font(22 * S, True), fill=INK)
    w = x1 - x0 - 2 * pad
    h = int(w * 9 / 16)
    pic = Image.open(picture).convert('RGB').resize((w, h), Image.LANCZOS)
    im.paste(pic, (x0 + pad, y0 + head))
    return (x0 + pad, y0 + head, x0 + pad + w, y0 + head + h)


def cover():
    W, H = 1920 * S, 960 * S
    im = Image.new('RGB', (W, H), BG)
    d = ImageDraw.Draw(im)
    # title block
    d.text((110 * S, 86 * S), 'PPTX', font=font(92 * S, True), fill=INK)
    tw = d.textlength('PPTX', font=font(92 * S, True))
    ax = 110 * S + tw + 34 * S
    arrow(d, ax, ax + 92 * S, 132 * S, WARM, 9 * S, 26 * S)
    arrow(d, ax + 92 * S, ax, 172 * S, COOL, 9 * S, 26 * S)
    d.text((ax + 92 * S + 34 * S, 86 * S), 'Figma', font=font(92 * S, True), fill=INK)
    d.text((112 * S, 222 * S), 'Import PowerPoint as editable layers. Export frames back to .pptx.', font=font(34 * S), fill=MUTED)
    # chips
    x = 112 * S
    for text in ('Runs locally, nothing uploaded', 'Large decks', 'Tables, shapes, SmartArt, charts', 'English / 中文'):
        f = ImageFont.truetype(FONTS + 'msyh.ttc', 24 * S) if '中' in text and os.path.exists(FONTS + 'msyh.ttc') else font(24 * S)
        w = d.textlength(text, font=f)
        d.rounded_rectangle([x, 296 * S, x + w + 44 * S, 348 * S], radius=26 * S, outline=LINE, width=2 * S, fill=PANEL)
        d.text((x + 22 * S, 305 * S), text, font=f, fill=INK)
        x += w + 44 * S + 16 * S
    # the two renders
    gt = os.path.join(ROOT, 'test', 'fixtures', 'sample', 'ground-truth')
    ours = os.path.join(ROOT, 'test', 'fixtures', 'sample', 'out', 'harness')
    left = (110 * S, 404 * S, 900 * S, 404 * S + 500 * S)
    right = (1020 * S, 404 * S, 1810 * S, 404 * S + 500 * S)
    card(im, d, left, os.path.join(gt, 'slide-06.png'), 'PowerPoint', WARM)
    # A screenshot of the frame the plugin made in Figma; the test renderer's picture if it is missing.
    real = os.path.join(HERE, 'figma-render-slide-06.png')
    px = card(im, d, right, real if os.path.exists(real) else os.path.join(ours, 'slide-06.png'), 'Figma  ·  editable layers', COOL)
    arrow(d, 922 * S, 998 * S, 630 * S, WARM, 7 * S, 20 * S)
    arrow(d, 998 * S, 922 * S, 672 * S, COOL, 7 * S, 20 * S)
    # The layout is 960 high; centre it on Figma's 1920x1080 thumbnail.
    out = Image.new('RGB', (1920, 1080), BG)
    out.paste(im.resize((1920, 960), Image.LANCZOS), (0, 60))
    out.save(os.path.join(HERE, 'cover-1920x1080.png'))


def carousel(index, slide, title, subtitle):
    """One carousel picture (1920x1080): PowerPoint's render beside the frame the plugin made in Figma."""
    W, H = 1920 * S, 1080 * S
    im = Image.new('RGB', (W, H), BG)
    d = ImageDraw.Draw(im)
    d.text((110 * S, 110 * S), title, font=font(72 * S, True), fill=INK)
    d.text((112 * S, 216 * S), subtitle, font=font(34 * S), fill=MUTED)
    gt = os.path.join(ROOT, 'test', 'fixtures', 'sample', 'ground-truth', 'slide-%02d.png' % slide)
    real = os.path.join(HERE, 'figma-render-slide-%02d.png' % slide)
    left = (110 * S, 340 * S, 900 * S, 340 * S + 500 * S)
    right = (1020 * S, 340 * S, 1810 * S, 340 * S + 500 * S)
    card(im, d, left, gt, 'PowerPoint', WARM)
    card(im, d, right, real, 'Figma  ·  editable layers', COOL)
    arrow(d, 922 * S, 998 * S, 566 * S, WARM, 7 * S, 20 * S)
    arrow(d, 998 * S, 922 * S, 608 * S, COOL, 7 * S, 20 * S)
    d.text((112 * S, 900 * S), 'Left: PowerPoint\'s own render of the sample deck.  Right: a screenshot of the frame the plugin created.', font=font(26 * S), fill=MUTED)
    im.resize((1920, 1080), Image.LANCZOS).save(os.path.join(HERE, 'carousel-%d.png' % index))


if __name__ == '__main__':
    icon()
    cover()
    carousel(1, 4, 'Shapes, flips and rotation', 'Preset shapes are drawn from their real outlines, mirrored and turned like the original.')
    carousel(2, 3, 'Tables keep their style', 'Header rows, banding, borders, merged cells and cell margins come from the deck.')
    carousel(3, 8, 'SmartArt stays editable', 'Diagrams arrive as shapes and text, not as a flat picture.')
    print('wrote store/icon-128.png, store/cover-1920x1080.png and store/carousel-1..3.png')
