"""Makes variable test fonts, and says with HarfBuzz what they look like at some places.

The letters are made-up boxes, so there is nothing to license.

    uv run --with fonttools --with uharfbuzz python variable_fonts.py ../produced/fonts
"""

import array
import json
import sys

import uharfbuzz as hb
from fontTools.designspaceLib import AxisDescriptor, AxisMappingDescriptor, DesignSpaceDocument, InstanceDescriptor, RuleDescriptor
from fontTools.designspaceLib import SourceDescriptor
from fontTools.feaLib.builder import addOpenTypeFeaturesFromString
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.t2CharStringPen import T2CharStringPen
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.ttLib import newTable
from fontTools.ttLib.tables.otBase import ValueRecord
from fontTools.varLib import build as build_variable

out = sys.argv[1]
names = [".notdef", "space", "A", "V", "o", "e", "eacute", "acutecomb", "f", "i", "f_i", "dollar", "dollar.bold"]
characters = {"space": " ", "A": "A", "V": "V", "o": "o", "e": "e", "eacute": "\u00e9", "acutecomb": "\u0301"}
characters |= {"f": "f", "i": "i", "dollar": "$"}
cmap = {ord(char): name for name, char in characters.items()}

# How wide letters are, how much wider their stems, how high they are, and how much they are kerned
masters = {
    "Regular": dict(place=dict(wght=400, wdth=100), wide=1, stem=0, high=700, kern=-80, fresh=0, mark=250, caret=260),
    "Thin": dict(place=dict(wght=100, wdth=100), wide=0.9, stem=-30, high=690, kern=-60, fresh=0, mark=231, caret=241),
    "Black": dict(place=dict(wght=900, wdth=100), wide=1.21, stem=85, high=733, kern=-131, fresh=-47, mark=303, caret=317),
    "Narrow": dict(place=dict(wght=400, wdth=75), wide=0.74, stem=-11, high=700, kern=-52, fresh=9, mark=187, caret=196),
}
widths = {"space": 250, "A": 700, "V": 680, "o": 520, "e": 510, "eacute": 510, "acutecomb": 200, "f": 300, "i": 240}
widths |= {"f_i": 520, ".notdef": 500, "dollar": 550, "dollar.bold": 560}


def width_of(master, name):
    return round(widths[name] * master["wide"])


def draw(pen, name, master):
    """A frame, whose hole is smaller in heavier letters."""
    if name == "space":
        return
    width, high, stem = width_of(master, name), master["high"], 60 + master["stem"] // 2
    if name == "acutecomb":
        pen.moveTo((40, high + 20))
        pen.lineTo((40, high + 90))
        pen.lineTo((width - 40, high + 90))
        pen.lineTo((width - 40, high + 20))
        pen.closePath()
        return
    pen.moveTo((40, 0))
    # Points on straight lines, so that some changes are left to be worked out
    pen.lineTo((40, high // 2))
    pen.lineTo((40, high))
    if name in ("o", "e"):
        if isinstance(pen, TTGlyphPen):
            pen.qCurveTo((width // 2, high + 40), (width - 40, high))
        else:
            pen.curveTo((width // 3, high + 30), (width * 2 // 3, high + 30), (width - 40, high))
    else:
        pen.lineTo((width - 40, high))
    pen.lineTo((width - 40, 0))
    pen.closePath()
    if name in ("A", "o", "dollar"):
        pen.moveTo((40 + stem, stem))
        pen.lineTo((width - 40 - stem, stem))
        pen.lineTo((width - 40 - stem, high - stem))
        pen.lineTo((40 + stem, high - stem))
        pen.closePath()


def features(master):
    return f"""
languagesystem DFLT dflt;
languagesystem latn dflt;
markClass acutecomb <anchor 100 {master["high"]}> @top;
feature liga {{ sub f i by f_i; }} liga;
feature ss01 {{ featureNames {{ name "Plain money"; }}; sub dollar by dollar.bold; }} ss01;
feature kern {{
  pos A V {master["kern"]};
  pos V A <{master["fresh"]} 0 {master["kern"]} 0>;
  pos V o {master["fresh"]};
  pos [e o] f {master["kern"] // 2};
  lookup fresh {{ pos V e {master["fresh"]}; }} fresh;
}} kern;
feature mark {{ pos base [e o A] <anchor {master["mark"]} {master["high"] + 3}> mark @top; }} mark;
table GDEF {{
  GlyphClassDef [space A V o e eacute f i dollar dollar.bold], [f_i], [acutecomb], ;
  LigatureCaretByPos f_i {master["caret"]};
}} GDEF;
"""


def build_master(style, truetype):
    master = masters[style]
    builder = FontBuilder(1000, isTTF=truetype)
    builder.setupGlyphOrder(names)
    builder.setupCharacterMap(cmap)
    drawn = {}
    for name in names:
        pen = TTGlyphPen(dict.fromkeys(names)) if truetype else T2CharStringPen(width_of(master, name), None)
        if truetype and name == "eacute":
            pen.addComponent("e", (1, 0, 0, 1, 0, 0))
            pen.addComponent("acutecomb", (1, 0, 0, 1, master["mark"] - 100, 3))
        else:
            draw(pen, name, master)
        drawn[name] = pen.glyph() if truetype else pen.getCharString()
    family = "Boxes Flex" if truetype else "Boxes Flex Cubic"
    if truetype:
        builder.setupGlyf(drawn)
    else:
        builder.setupCFF(f"{family.replace(' ', '')}-{style}", {}, drawn, {})
    left = {name: 0 if name == "space" else 40 for name in names}
    builder.setupHorizontalMetrics({name: (width_of(master, name), left[name]) for name in names})
    builder.setupHorizontalHeader(ascent=800, descent=-200, lineGap=90)
    builder.setupNameTable(dict(familyName=family, styleName=style, fullName=f"{family} {style}", psName=f"{family.replace(' ', '')}-{style}"))
    builder.setupOS2(
        usWeightClass=master["place"]["wght"],
        sTypoAscender=800,
        sTypoDescender=-200,
        sCapHeight=master["high"],
        sxHeight=master["high"] - 200,
        usWinAscent=850,
        usWinDescent=220,
        fsSelection=0x40,
    )
    builder.setupPost(underlinePosition=-100 + master["stem"] // 3, underlineThickness=50 + master["stem"] // 3)
    builder.setupHead(unitsPerEm=1000, created=3786912000, modified=3786912000)
    font = builder.font
    font.recalcTimestamp = False
    if truetype:
        font["cvt "] = newTable("cvt ")
        font["cvt "].values = array.array("h", [60 + master["stem"], master["high"], 17])
    addOpenTypeFeaturesFromString(font, features(master))
    return font


def build(truetype, linked=False):
    space = DesignSpaceDocument()
    weight = AxisDescriptor(tag="wght", name="Weight", minimum=100, default=400, maximum=900)
    weight.map = [(100, 100), (400, 400), (700, 610), (900, 900)]
    space.addAxis(weight)
    space.addAxis(AxisDescriptor(tag="wdth", name="Width", minimum=75, default=100, maximum=100))
    if linked:
        # The heavier, the narrower: one axis moves another
        space.addAxisMapping(
            AxisMappingDescriptor(
                inputLocation=dict(Weight=900, Width=100), outputLocation=dict(Weight=850, Width=85)
            )
        )
    for style, master in masters.items():
        location = dict(Weight=master["place"]["wght"], Width=master["place"]["wdth"])
        space.addSource(SourceDescriptor(font=build_master(style, truetype), name=style, location=location))
    for style, wght, wdth in (("Regular", 400, 100), ("Bold", 610, 100), ("Narrow Black", 900, 75)):
        location = dict(Weight=wght, Width=wdth)
        space.addInstance(InstanceDescriptor(styleName=style, familyName="Boxes Flex", location=location))
    # Heavy letters get another dollar sign
    space.addRule(
        RuleDescriptor(
            name="heavy",
            conditionSets=[[dict(name="Weight", minimum=560, maximum=900)]],
            subs=[("dollar", "dollar.bold")],
        )
    )
    font, _, _ = build_variable(space, optimize=True)
    font.recalcTimestamp = False
    without_zeros(font)
    return font


def without_zeros(font):
    """Leaves out kerning of 0 where only its changes matter, as other tools write it."""
    for lookup in font["GPOS"].table.LookupList.Lookup:
        for table in lookup.SubTable:
            records = [pair for own in getattr(table, "PairSet", []) for pair in own.PairValueRecord]
            if records and all(pair.Value1.XAdvance == 0 for pair in records):
                for pair in records:
                    device = pair.Value1.XAdvDevice
                    pair.Value1 = ValueRecord()
                    pair.Value1.XAdvDevice = device
                table.ValueFormat1 = 0x40


def outline(font, glyph):
    """What a glyph draws, with every curve as a cubic one and without the lines that close it."""
    drawn = []

    def close(data):
        start = next(command for command in reversed(drawn) if command[0] == "M")
        if drawn[-1][0] == "L" and drawn[-1][1:] == start[1:]:
            drawn.pop()

    def quadratic(x1, y1, x, y, data):
        x0, y0 = drawn[-1][-2:]
        drawn.append(["C", x0 + (x1 - x0) * 2 / 3, y0 + (y1 - y0) * 2 / 3, x + (x1 - x) * 2 / 3, y + (y1 - y) * 2 / 3, x, y])

    pen = hb.DrawFuncs()
    pen.set_move_to_func(lambda x, y, data: drawn.append(["M", x, y]))
    pen.set_line_to_func(lambda x, y, data: drawn.append(["L", x, y]))
    pen.set_quadratic_to_func(quadratic)
    pen.set_cubic_to_func(lambda *values: drawn.append(["C", *values[:6]]))
    pen.set_close_path_func(close)
    font.draw_glyph(glyph, pen, None)
    return [[command[0], *(round(value, 2) for value in command[1:])] for command in drawn]


cases = []
for file, truetype, linked in (
    ("boxes-flex.ttf", True, False),
    ("boxes-flex.otf", False, False),
    ("boxes-flex-linked.ttf", True, True),
):
    build(truetype, linked).save(f"{out}/{file}")
    face = hb.Face(hb.Blob.from_file_path(f"{out}/{file}"))
    for values in ({}, {"wght": 650}, {"wght": 180, "wdth": 81.5}, {"wght": 900, "wdth": 75}):
        font = hb.Font(face)
        font.set_variations(values)
        lines = []
        for text in ("AVAVo $fi", "VeoV", "of ef", "e\u0301o\u0301A\u0301\u00e9"):
            buffer = hb.Buffer()
            buffer.add_str(text)
            buffer.guess_segment_properties()
            hb.shape(font, buffer, {})
            glyphs = [
                [names[info.codepoint], at.x_advance, at.x_offset, at.y_offset]
                for info, at in zip(buffer.glyph_infos, buffer.glyph_positions)
            ]
            lines.append({"text": text, "glyphs": glyphs})
        letters = {char: outline(font, names.index(name)) for name, char in characters.items() if name in ("A", "o", "eacute")}
        cases.append({"font": file, "values": values, "lines": lines, "outlines": letters})
with open(f"{out}/flexed.json", "w") as file:
    json.dump({"names": names, "cases": cases}, file, indent=1, ensure_ascii=True)
    file.write("\n")
