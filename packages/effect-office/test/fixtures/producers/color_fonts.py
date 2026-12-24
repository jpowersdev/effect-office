"""Makes test fonts whose glyphs have colors, in each of the ways a font can say so.

The shapes and pictures are made up, so there is nothing to license.

    uv run --with fonttools --with uharfbuzz --with pillow python color_fonts.py ../produced/fonts

It also says with HarfBuzz (`hb-raster`) what color each glyph has at some points.
"""

import io
import json
import subprocess
import sys
import tempfile
from pathlib import Path

from fontTools.colorLib.builder import buildCOLR, buildCPAL
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.ttLib import TTFont, newTable
from fontTools.ttLib.tables import otTables as ot
from fontTools.ttLib.tables.BitmapGlyphMetrics import BigGlyphMetrics, SmallGlyphMetrics
from fontTools.ttLib.tables.C_B_D_T_ import cbdt_bitmap_format_17, cbdt_bitmap_format_18, cbdt_bitmap_format_19
from fontTools.ttLib.tables.E_B_L_C_ import (
    BitmapSizeTable, SbitLineMetrics, Strike, eblc_index_sub_table_1, eblc_index_sub_table_2,
    eblc_index_sub_table_3, eblc_index_sub_table_4, eblc_index_sub_table_5,
)
from fontTools.ttLib.tables.sbixGlyph import Glyph as SbixGlyph
from fontTools.ttLib.tables.sbixStrike import Strike as SbixStrike
from fontTools.varLib.builder import buildVarData, buildVarRegionList, buildVarStore
from PIL import Image

out = Path(sys.argv[1])


def pen_of(name):
    pen = TTGlyphPen(None)
    def poly(*points):
        pen.moveTo(points[0])
        for point in points[1:]:
            pen.lineTo(point)
        pen.closePath()
    if name == "square":
        poly((100, 0), (100, 700), (800, 700), (800, 0))
    elif name == "diamond":
        poly((450, 0), (100, 350), (450, 700), (800, 350))
    elif name == "half":
        poly((100, 0), (100, 700), (450, 700), (450, 0))
    elif name == "round":
        pen.moveTo((100, 350))
        pen.qCurveTo((100, 700), (450, 700))
        pen.qCurveTo((800, 700), (800, 350))
        pen.qCurveTo((800, 0), (450, 0))
        pen.qCurveTo((100, 0), (100, 350))
        pen.closePath()
    elif name == "letter":
        poly((100, 0), (100, 700), (300, 700), (300, 0))
    return pen.glyph()


def builder(letters, title, shapes=("square", "diamond", "half", "round", "letter")):
    order = [".notdef", "space", *shapes, *letters]
    font = FontBuilder(1000, isTTF=True)
    font.setupGlyphOrder(order)
    font.setupCharacterMap({32: "space"} | ({ord("x"): "letter"} if "letter" in shapes else {}) | {ord(char): name for name, char in letters.items()})
    font.setupGlyf({name: pen_of(name) for name in order})
    font.setupHorizontalMetrics({name: (900, 100 if name in shapes else 0) for name in order})
    font.setupHorizontalHeader(ascent=800, descent=-200)
    font.setupNameTable({"familyName": title, "styleName": "Regular"})
    font.setupOS2(sTypoAscender=800, sTypoDescender=-200, usWinAscent=800, usWinDescent=200)
    font.setupPost()
    # The same bytes each time
    font.font["head"].created = font.font["head"].modified = 3_800_000_000
    font.font.recalcTimestamp = False
    return font


red, green, blue, gold, veil = range(5)
palettes = [
    [(0.8, 0.1, 0.1, 1), (0.1, 0.6, 0.2, 1), (0.1, 0.2, 0.8, 1), (0.95, 0.75, 0.1, 1), (0, 0, 0, 0.5)],
    [(0.5, 0, 0.5, 1), (0, 0.5, 0.5, 1), (1, 0.5, 0, 1), (0.6, 0.6, 0.6, 1), (1, 1, 1, 0.5)],
]
text = 0xFFFF

P = ot.PaintFormat
E = ot.ExtendMode


def solid(color, alpha=1):
    return dict(Format=P.PaintSolid, PaletteIndex=color, Alpha=alpha)


def glyph(name, paint):
    return dict(Format=P.PaintGlyph, Glyph=name, Paint=paint)


def line(*stops, extend="pad"):
    return dict(Extend=extend, ColorStop=[dict(StopOffset=at, PaletteIndex=color, Alpha=alpha) for at, color, alpha in stops])


def linear(color_line, x0, y0, x1, y1, x2, y2):
    return dict(Format=P.PaintLinearGradient, ColorLine=color_line, x0=x0, y0=y0, x1=x1, y1=y1, x2=x2, y2=y2)


def radial(color_line, x0, y0, r0, x1, y1, r1):
    return dict(Format=P.PaintRadialGradient, ColorLine=color_line, x0=x0, y0=y0, r0=r0, x1=x1, y1=y1, r1=r1)


def sweep(color_line, x, y, start, end):
    return dict(Format=P.PaintSweepGradient, ColorLine=color_line, centerX=x, centerY=y, startAngle=start, endAngle=end)


def mix(mode, over, under):
    return dict(Format=P.PaintComposite, CompositeMode=mode, SourcePaint=over, BackdropPaint=under)


def layers(*paints):
    return dict(Format=P.PaintColrLayers, Layers=list(paints))


two = line((0, red, 1), (1, blue, 1))
three = line((0, red, 1), (0.5, gold, 1), (1, blue, 1))
fading = line((0, red, 1), (1, blue, 0))
under = glyph("half", solid(blue))
over = glyph("diamond", solid(gold))
flag = glyph("half", solid(green))

paints = {
    "solid": ("a", glyph("round", solid(red))),
    "clear": ("b", glyph("round", solid(red, 0.4))),
    "ink": ("c", layers(glyph("square", solid(gold)), glyph("diamond", solid(text)))),
    "linear": ("d", glyph("square", linear(three, 100, 0, 800, 0, 100, 700))),
    "leaning": ("e", glyph("square", linear(two, 100, 0, 800, 0, 400, 700))),
    "repeated": ("f", glyph("square", linear(line((0, red, 1), (1, gold, 1), extend="repeat"), 300, 0, 500, 0, 300, 100))),
    "reflected": ("g", glyph("square", linear(line((0.2, red, 1), (0.8, gold, 1), extend="reflect"), 200, 0, 500, 200, 100, 150))),
    "fading": ("h", glyph("square", linear(fading, 100, 0, 800, 0, 100, 700))),
    "radial": ("i", glyph("square", radial(three, 450, 350, 0, 450, 350, 350))),
    "ring": ("j", glyph("square", radial(line((0, red, 1), (1, blue, 1), extend="reflect"), 350, 350, 50, 450, 350, 200))),
    "cone": ("k", glyph("square", radial(two, 250, 350, 50, 600, 350, 150))),
    "shrinking": ("l", glyph("square", radial(line((-0.5, red, 1), (1, blue, 1)), 450, 350, 100, 450, 350, 350))),
    "sweep": ("m", glyph("round", sweep(three, 430, 330, 0, 360))),
    "sweeppart": ("n", glyph("round", sweep(line((0, red, 1), (1, blue, 1), extend="reflect"), 430, 330, 30, 120))),
    "sweepfade": ("o", glyph("round", sweep(fading, 430, 330, 45, 315))),
    "edge": ("p", glyph("square", linear(line((0.5, red, 1), (0.5, blue, 1)), 100, 0, 800, 0, 100, 700))),
    "moved": ("q", dict(Format=P.PaintTranslate, dx=150, dy=-100, Paint=flag)),
    "scaled": ("r", dict(Format=P.PaintScale, scaleX=0.5, scaleY=1.2, Paint=flag)),
    "scaledabout": ("s", dict(Format=P.PaintScaleAroundCenter, scaleX=0.5, scaleY=0.8, centerX=450, centerY=350, Paint=flag)),
    "even": ("t", dict(Format=P.PaintScaleUniform, scale=0.6, Paint=flag)),
    "evenabout": ("u", dict(Format=P.PaintScaleUniformAroundCenter, scale=0.6, centerX=450, centerY=350, Paint=flag)),
    "turned": ("v", dict(Format=P.PaintRotate, angle=20, Paint=flag)),
    "turnedabout": ("w", dict(Format=P.PaintRotateAroundCenter, angle=60, centerX=450, centerY=350, Paint=flag)),
    "skewed": ("y", dict(Format=P.PaintSkew, xSkewAngle=-20, ySkewAngle=10, Paint=flag)),
    "skewedabout": ("z", dict(Format=P.PaintSkewAroundCenter, xSkewAngle=20, ySkewAngle=-15, centerX=275, centerY=350, Paint=flag)),
    "matrix": ("A", dict(Format=P.PaintTransform, Transform=(0.8, 0.2, -0.3, 0.7, 150, 60), Paint=flag)),
    "inner": ("B", glyph("square", dict(Format=P.PaintRotateAroundCenter, angle=45, centerX=450, centerY=350, Paint=linear(three, 100, 0, 800, 0, 100, 700)))),
    "other": ("C", dict(Format=P.PaintTranslate, dx=50, dy=50, Paint=dict(Format=P.PaintColrGlyph, Glyph="boxed"))),
    "boxed": ("D", glyph("square", solid(blue))),
    "cut": ("E", glyph("round", layers(glyph("square", solid(gold)), glyph("half", solid(red))))),
}
modes = [
    "clear", "src", "dest", "src_over", "dest_over", "src_in", "dest_in", "src_out", "dest_out", "src_atop", "dest_atop",
    "xor", "plus", "screen", "overlay", "darken", "lighten", "color_dodge", "color_burn", "hard_light", "soft_light",
    "difference", "exclusion", "multiply", "hsl_hue", "hsl_saturation", "hsl_color", "hsl_luminosity",
]
for number, mode in enumerate(modes):
    paints[f"mix.{mode}"] = (chr(0x4E00 + number), mix(mode, over, under))
clips = {"boxed": (200, 100, 700, 500)}


def color_font():
    font = builder({name: char for name, (char, _) in paints.items()} | {"old": "O"}, "Boxes Color")
    font.font["CPAL"] = buildCPAL(
        palettes,
        [1, 2],
        ["Day", "Night"],
        ["Red", "Green", "Blue", "Gold", "Veil"],
        font.font["name"],
    )
    glyphs = {name: paint for name, (_, paint) in paints.items()}
    font.font["COLR"] = buildCOLR(
        glyphs | {"old": [("square", red), ("diamond", gold), ("half", veil), ("letter", text)]},
        glyphMap=font.font.getReverseGlyphMap(),
        clipBoxes=clips,
    )
    font.save(out / "color-paint.ttf")


def old_font():
    font = builder({"old": "O", "plain": "p"}, "Boxes Layers")
    font.font["CPAL"] = buildCPAL(palettes)
    font.font["COLR"] = buildCOLR({"old": [("square", red), ("diamond", gold), ("half", veil), ("letter", text)]}, version=0)
    font.save(out / "color-layers.ttf")


def variable_font():
    font = builder({"solid": "a", "linear": "d", "moved": "q", "matrix": "A", "sweep": "m"}, "Boxes Color Flex")
    font.setupFvar([("wght", 400, 400, 900, "Weight")], [])
    font.font["CPAL"] = buildCPAL(palettes)
    region = buildVarRegionList([{"wght": (0, 1, 1)}], ["wght"])
    # One number after the other, as paints name them by the first of theirs
    deltas = []
    def varies(*amounts):
        deltas.extend([amount] for amount in amounts)
        return len(deltas) - len(amounts)
    f2 = 16384
    glyphs = {
        "solid": glyph("round", dict(Format=P.PaintVarSolid, PaletteIndex=red, Alpha=1, VarIndexBase=varies(-f2 // 2))),
        "linear": glyph("square", dict(
            Format=P.PaintVarLinearGradient,
            ColorLine=dict(Extend="pad", ColorStop=[
                dict(StopOffset=0, PaletteIndex=red, Alpha=1, VarIndexBase=varies(f2 // 4, 0)),
                dict(StopOffset=1, PaletteIndex=blue, Alpha=1, VarIndexBase=varies(0, -f2 // 2)),
            ]),
            x0=100, y0=0, x1=800, y1=0, x2=100, y2=700, VarIndexBase=varies(100, 0, -100, 0, 100, 0),
        )),
        "moved": dict(Format=P.PaintVarTranslate, dx=0, dy=0, Paint=flag, VarIndexBase=varies(200, -100)),
        "matrix": dict(
            Format=P.PaintVarTransform,
            Transform=dict(xx=1, yx=0, xy=0, yy=1, dx=0, dy=0, VarIndexBase=varies(-32768 // 2, 0, 0, 0, 65536 * 5 // 100, 0)),
            Paint=flag,
        ),
        "sweep": glyph("round", dict(
            Format=P.PaintVarSweepGradient, ColorLine=dict(Extend="pad", ColorStop=[
                dict(StopOffset=0, PaletteIndex=red, Alpha=1), dict(StopOffset=1, PaletteIndex=blue, Alpha=1),
            ]),
            centerX=450, centerY=350, startAngle=0, endAngle=180, VarIndexBase=varies(-50, 50, 0, f2 // 2),
        )),
    }
    clip = (100, 0, 450, 700, varies(200, -100, 200, -100))
    store = buildVarStore(region, [buildVarData([0], deltas, optimize=False)])
    font.font["COLR"] = buildCOLR(glyphs, version=1, glyphMap=font.font.getReverseGlyphMap(), varStore=store, clipBoxes={"moved": clip})
    font.save(out / "color-flex.ttf")


def picture(size, *colors):
    """Quarters of colors: above left, above right, below left, below right."""
    image = Image.new("RGBA", size)
    for y in range(size[1]):
        for x in range(size[0]):
            image.putpixel((x, y), colors[(2 if y >= size[1] // 2 else 0) + (1 if x >= size[0] // 2 else 0)])
    data = io.BytesIO()
    image.save(data, "PNG")
    return data.getvalue()


one = picture((16, 16), (204, 26, 26, 255), (26, 153, 51, 255), (26, 51, 204, 255), (242, 191, 26, 128))
other = picture((20, 12), (128, 0, 128, 255), (0, 128, 128, 255), (255, 128, 0, 255), (0, 0, 0, 0))


def apple_font():
    font = builder({"face": "a", "small": "b", "same": "c", "turned": "d", "raised": "e"}, "Boxes Pictures")
    def shown(name, data=one, x=0, y=0):
        return SbixGlyph(glyphName=name, graphicType="png ", imageData=data, originOffsetX=x, originOffsetY=y)
    glyphs = {
        "face": shown("face", x=1, y=-2),
        "small": shown("small", data=other),
        "same": SbixGlyph(glyphName="same", graphicType="dupe", referenceGlyphName="face"),
        "turned": SbixGlyph(glyphName="turned", graphicType="flip", referenceGlyphName="face"),
        "raised": shown("raised", data=other),
    }
    # A picture is placed from the corner of the outline
    pen = TTGlyphPen(None)
    pen.moveTo((200, 150)); pen.lineTo((210, 160)); pen.lineTo((200, 160)); pen.closePath()
    font.font["glyf"]["raised"] = pen.glyph()
    font.font["hmtx"]["raised"] = (900, 200)
    sbix = font.font["sbix"] = newTable("sbix")
    for size in (20, 10):
        strike = SbixStrike(ppem=size, resolution=72)
        for name, picture_ in glyphs.items():
            strike.glyphs[name] = picture_ if size == 20 else shown(name, data=other)
        sbix.strikes[size] = strike
    font.save(out / "color-sbix.ttf")


def google_font():
    names = {f"index{i}": char for i, char in enumerate("abcde", 1)}
    font = builder(names, "Boxes Bitmaps", shapes=())
    tables = [eblc_index_sub_table_1, eblc_index_sub_table_2, eblc_index_sub_table_3, eblc_index_sub_table_4, eblc_index_sub_table_5]
    formats = [cbdt_bitmap_format_17, cbdt_bitmap_format_19, cbdt_bitmap_format_18, cbdt_bitmap_format_17, cbdt_bitmap_format_19]

    def measures(kind, width, height):
        own = kind()
        own.height, own.width = height, width
        fields = dict(BearingX=2, BearingY=14, Advance=18) if kind is SmallGlyphMetrics else dict(
            horiBearingX=2, horiBearingY=14, horiAdvance=18, vertBearingX=0, vertBearingY=0, vertAdvance=20)
        for key, value in fields.items():
            setattr(own, key, value)
        return own

    strike = Strike()
    table = strike.bitmapSizeTable = BitmapSizeTable()
    for side in ("hori", "vert"):
        own = SbitLineMetrics()
        for key in ("ascender", "descender", "widthMax", "caretSlopeNumerator", "caretSlopeDenominator", "caretOffset",
                    "minOriginSB", "minAdvanceSB", "maxBeforeBL", "minAfterBL", "pad1", "pad2"):
            setattr(own, key, 0)
        setattr(table, side, own)
    table.colorRef, table.startGlyphIndex, table.endGlyphIndex = 0, 2, 6
    table.ppemX, table.ppemY, table.bitDepth, table.flags = 20, 20, 32, 1
    data = {}
    for i, name in enumerate(names):
        image, width, height = (one, 16, 16) if i % 2 == 0 else (other, 20, 12)
        bitmap = formats[i](b"", None)
        bitmap.imageData = image
        if formats[i] is not cbdt_bitmap_format_19:
            bitmap.metrics = measures(BigGlyphMetrics if formats[i] is cbdt_bitmap_format_18 else SmallGlyphMetrics, width, height)
        data[name] = bitmap
        index = tables[i](b"", None)
        index.names = [name]
        index.indexFormat, index.imageFormat = i + 1, {0: 17, 1: 19, 2: 18, 3: 17, 4: 19}[i]
        index.firstGlyphIndex = index.lastGlyphIndex = 2 + i
        if i in (1, 4):
            index.imageSize = 4 + len(image)
            index.metrics = measures(BigGlyphMetrics, width, height)
        strike.indexSubTables.append(index)
    font.font["CBLC"], font.font["CBDT"] = newTable("CBLC"), newTable("CBDT")
    font.font["CBLC"].version = font.font["CBDT"].version = 3.0
    font.font["CBLC"].strikes, font.font["CBDT"].strikeData = [strike], [data]
    # As these fonts are: nothing but pictures
    del font.font["glyf"], font.font["loca"]
    font.save(out / "color-cbdt.ttf")


def svg_font():
    letters = {name: char for name, char in zip(
        ["shapes", "styled", "used", "gradients", "clipped", "stroked", "masked", "image", "scaled"], "abcdefghi")}
    font = builder(letters, "Boxes Drawings")
    number = font.font.getReverseGlyphMap()
    font.font["CPAL"] = buildCPAL(palettes)
    head = 'xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"'
    import base64
    bodies = {
        "shapes": '<rect x="100" y="-700" width="300" height="300" rx="80" fill="#c11"/><circle cx="650" cy="-550" r="150" fill="rgb(20,150,60)"/>'
                  '<ellipse cx="250" cy="-150" rx="150" ry="100" fill="navy"/><polygon points="500,0 800,0 650,-300" fill="gold" fill-opacity=".5"/>',
        "styled": '<style>.a{fill:#102fd0} #b,rect.c{fill:var(--color1,red)} rect{fill:orange}</style><rect class="a" x="100" y="-700" width="300" height="300"/>'
                  '<rect id="b" x="450" y="-700" width="300" height="300"/><rect x="100" y="-350" width="300" height="300"/>'
                  '<rect class="a" x="450" y="-350" width="300" height="300" style="fill:var(--color9,purple)"/><g color="teal"><path fill="currentColor" d="M0 0h900v80H0z"/></g>',
        "used": '<defs><g id="part"><path d="M0 0h200v200h-200z"/></g></defs><use xlink:href="#part" x="100" y="-600" fill="red"/>'
                '<use href="#part" transform="translate(600 -300) rotate(45)" fill="context-fill"/>',
        "gradients": '<defs><linearGradient id="g1"><stop offset="0" stop-color="red"/><stop offset="100%" stop-color="blue" stop-opacity=".5"/></linearGradient>'
                     '<linearGradient id="g2" xlink:href="#g1" x1="0" y1="0" x2="0" y2=".25" spreadMethod="reflect"/>'
                     '<radialGradient id="g3" gradientUnits="userSpaceOnUse" cx="650" cy="-150" r="150" fx="600" fy="-200" gradientTransform="translate(0 0)"><stop offset=".2" stop-color="gold"/><stop offset="1" stop-color="green"/></radialGradient></defs>'
                     '<rect x="100" y="-700" width="700" height="150" fill="url(#g1)"/><rect x="100" y="-500" width="300" height="400" fill="url(#g2)"/><circle cx="650" cy="-150" r="150" fill="url(#g3)"/>',
        "clipped": '<clipPath id="c"><circle cx="450" cy="-350" r="300"/></clipPath><g clip-path="url(#c)" opacity=".6"><rect x="100" y="-700" width="350" height="700" fill="crimson"/>'
                   '<rect x="300" y="-700" width="500" height="700" fill="steelblue"/></g>',
        "stroked": '<path d="M150 -100L450 -600L750 -100" fill="none" stroke="purple" stroke-width="80" stroke-linejoin="round" stroke-linecap="square"/>'
                   '<path d="M100 -50H800" stroke="black" stroke-width="40" stroke-dasharray="100 50"/>',
        "masked": '<mask id="m" maskUnits="userSpaceOnUse" x="0" y="-800" width="900" height="900"><rect x="100" y="-700" width="350" height="700" fill="white"/><rect x="450" y="-700" width="350" height="700" fill="#808080"/></mask>'
                  '<rect x="100" y="-700" width="700" height="700" fill="green" mask="url(#m)"/>',
        "image": f'<image x="100" y="-700" width="600" height="600" xlink:href="data:image/png;base64,{base64.b64encode(one).decode()}"/>',
    }
    documents = [(f'<svg {head}><g id="glyph{number[name]}">{body}</g></svg>', number[name]) for name, body in bodies.items()]
    documents.append((f'<svg {head} id="glyph{number["scaled"]}" viewBox="0 100 100 100"><rect x="10" y="30" width="70" height="70" fill="tomato"/></svg>', number["scaled"]))
    font.font["SVG "] = newTable("SVG ")
    font.font["SVG "].docList = [[text_, at, at] for text_, at in documents]
    font.font["SVG "].compressed = False
    font.save(out / "color-svg.ttf")


color_font()
old_font()
variable_font()
apple_font()
google_font()
svg_font()

# What HarfBuzz shows, on white: the colors in the middle of squares of 100 units, from above left


def samples(file, char, *options):
    size = 180
    with tempfile.TemporaryDirectory() as folder:
        shown = Path(folder) / "shown.png"
        subprocess.run(
            ["hb-raster", "--font-size", str(size), "--margin", "0", "--logical", "--paint", "--output-file", str(shown),
             *options, str(out / file), char],
            check=True,
        )
        image = Image.open(shown).convert("RGB")
    assert image.size == (size * 9 // 10, size), image.size
    step = size / 10
    return " ".join(
        "".join("%02x%02x%02x" % image.getpixel((int((x + 0.5) * step), int((y + 0.5) * step))) + "," for x in range(9))[:-1]
        for y in range(10)
    )


# HarfBuzz shows nothing where all stops of a gradient are at one place
cases = [("color-paint.ttf", char, name, []) for name, (char, _) in paints.items() if name != "edge"]
cases += [("color-paint.ttf", char, name, ["--font-palette", "1"]) for char, name in [("O", "old"), ("d", "linear")]]
cases += [("color-layers.ttf", char, name, []) for char, name in [("O", "old")]]
cases += [("color-flex.ttf", char, name, options) for char, name in
          [("a", "solid"), ("d", "linear"), ("q", "moved"), ("A", "matrix"), ("m", "sweep")]
          for options in ([], ["--variations", "wght=900"], ["--variations", "wght=650"])]

shown = [dict(font=file, text=char, name=name, options=options, colors=samples(file, char, *options)) for file, char, name, options in cases]
(out / "colored.json").write_text("[\n" + ",\n".join(json.dumps(case) for case in shown) + "\n]\n")
