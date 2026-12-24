"""Makes the test fonts, and shapes text with them in HarfBuzz to say what is right.

The letters are made-up boxes, so there is nothing to license.

    uv run --with fonttools --with brotli --with uharfbuzz python fonts.py ../produced/fonts
"""

import json
import struct
import sys

import uharfbuzz as hb
from fontTools.feaLib.builder import addOpenTypeFeaturesFromString
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.t2CharStringPen import T2CharStringPen
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.ttLib import TTCollection, TTFont
from fontTools.ttLib.tables.DefaultTable import DefaultTable
from fontTools.ttLib.woff2 import WOFF2FlavorData

out = sys.argv[1]

# name: (characters, width, height)
glyphs = {
    ".notdef": ("", 500, 700),
    "space": (" \u00a0", 250, 0),
    "A": ("A", 700, 700),
    "V": ("V", 680, 690),
    "T": ("T", 610, 680),
    "a": ("a", 500, 480),
    "e": ("e", 510, 490),
    "f": ("f", 300, 720),
    "i": ("i", 240, 650),
    "l": ("l", 230, 710),
    "o": ("o", 520, 485),
    "c": ("c", 470, 475),
    "x": ("x", 480, 470),
    "hyphen": ("-", 330, 260),
    "one": ("1", 380, 660),
    "two": ("2", 540, 670),
    "slash": ("/", 350, 720),
    "ve": ("\u0432", 495, 465),
    "acutecomb": ("\u0301", 200, 760),
    "dotbelowcomb": ("\u0323", 180, 90),
    "eacute": ("\u00e9", 510, 740),
    "dotlessi": ("\u0131", 235, 470),
    "f_f": ("", 580, 725),
    "f_i": ("", 520, 730),
    "f_f_i": ("", 800, 735),
    "a.sc": ("", 560, 500),
    "one.tnum": ("", 540, 661),
    "x.alt1": ("", 481, 471),
    "x.alt2": ("", 482, 472),
    "e.end": ("", 511, 491),
    "i.trk": ("", 241, 651),
    "ve.srb": ("", 496, 466),
}
names = list(glyphs)
cmap = {ord(char): name for name, (chars, _, _) in glyphs.items() for char in chars}

features = """
languagesystem DFLT dflt;
languagesystem latn dflt;
languagesystem latn TRK;
languagesystem cyrl dflt;
languagesystem cyrl SRB;
@above = [acutecomb];
markClass acutecomb <anchor 100 500> @top;
markClass dotbelowcomb <anchor 90 0> @bottom;
feature ccmp { sub i' @above by dotlessi; } ccmp;
feature locl {
  script latn; language TRK exclude_dflt; sub i by i.trk;
  script cyrl; language SRB exclude_dflt; sub ve by ve.srb;
} locl;
feature liga { sub f f i by f_f_i; sub f f by f_f; sub f i by f_i; } liga;
feature calt { ignore sub e' [a e o c x]; sub [c o] e' by e.end; } calt;
feature smcp { sub a by a.sc; } smcp;
feature tnum { sub one by one.tnum; } tnum;
feature salt { sub x from [x.alt1 x.alt2]; } salt;
feature kern { pos A V -80; pos T [a e o] -60; pos [V A] T -35; enum pos f [a o] -12; } kern;
feature mark {
  pos base [e x a dotlessi] <anchor 250 520> mark @top <anchor 240 -10> mark @bottom;
  pos ligature f_i <anchor 150 740> mark @top ligComponent <anchor 400 745> mark @top;
} mark;
feature mkmk { pos mark acutecomb <anchor 100 800> mark @top; } mkmk;
table GDEF {
  GlyphClassDef [space A V T a e f i l o c x hyphen one two slash ve eacute dotlessi], [f_f f_i f_f_i],
    [acutecomb dotbelowcomb], ;
} GDEF;
"""

# Letters that join on from each other. `right_to_left` keeps the end of a word on the line, not its start.
joined = """
languagesystem DFLT dflt;
languagesystem latn dflt;
@above = [acutecomb];
markClass acutecomb <anchor 100 500> @top;
lookup up {
  pos cursive a <anchor 40 10> <anchor 460 60>;
  pos cursive e <anchor 30 -20> <anchor 470 90>;
  pos cursive o <anchor 20 15> <anchor 500 -45>;
} up;
lookup down {
  lookupflag RightToLeft IgnoreMarks;
  pos cursive c <anchor 25 70> <anchor 430 -10>;
  pos cursive x <anchor 35 -30> <anchor 440 20>;
} down;
lookup across {
  lookupflag RightToLeft;
  pos cursive x <anchor 35 5> <anchor 440 25>;
  pos cursive a <anchor 45 -15> <anchor 455 35>;
} across;
feature curs { lookup up; lookup down; } curs;
feature ss01 { lookup across; } ss01;
feature mark { pos base [e x a c] <anchor 250 520> mark @top; } mark;
table GDEF {
  GlyphClassDef [space A V T a e f i l o c x hyphen one two slash ve eacute dotlessi], , [acutecomb dotbelowcomb], ;
} GDEF;
"""

# Ligatures and kerning, but no word on where marks go
unplaced = """
languagesystem DFLT dflt;
feature liga { sub f i by f_i; } liga;
"""


# Marks that find their place before their letters move up and down
raised = """
languagesystem DFLT dflt;
@above = [acutecomb];
markClass acutecomb <anchor 100 500> @top;
lookup above { pos base [e x a c] <anchor 250 520> mark @top; } above;
lookup up {
  lookupflag RightToLeft IgnoreMarks;
  pos cursive a <anchor 40 10> <anchor 460 60>;
  pos cursive e <anchor 30 -20> <anchor 470 90>;
} up;
feature mark { lookup above; } mark;
feature curs { lookup up; } curs;
table GDEF { GlyphClassDef [a e x c], , [acutecomb], ; } GDEF;
"""

# Fractions; kerning comes in classes, in the table from before OpenType
older = """
languagesystem DFLT dflt;
feature numr { sub one by one.tnum; } numr;
feature dnom { sub two by x.alt2; } dnom;
"""

# Letters for lines that go down the page: signs take other forms there, some pairs sit closer, and
# the letter of a script written downwards lies on its side in the font.
tall_glyphs = {
    **glyphs,
    "ichi": ("\u4e00", 1000, 520),
    "san": ("\u4e09", 1000, 800),
    "ko": ("\u3053", 1000, 720),
    "comma-ja": ("\u3001", 1000, 150),
    "comma-ja.vert": ("", 1000, 840),
    "bracket": ("\uff08", 1000, 830),
    "ma": ("\u182e", 450, 300),
}
tall = """
languagesystem DFLT dflt;
languagesystem kana dflt;
languagesystem hani dflt;
feature vert { sub comma-ja by comma-ja.vert; } vert;
feature liga { sub f i by f_i; } liga;
feature vkrn { pos san ichi -90; } vkrn;
feature kern { pos san ichi -30; } kern;
"""
# How far down the page the next letter is, and how far above its outline a letter starts
tall_metrics = {"ichi": (700, 90), "comma-ja.vert": (500, 20)}


def class_kerning():
    """Kerning between classes: rows for A and T, columns for V and a."""
    first, last = names.index("A"), names.index("a")
    order = names[first : last + 1]
    grid = struct.pack(">9h", 0, 0, 0, 0, -75, -5, 0, 15, -65)
    lefts = [14 + 6 * {"A": 1, "T": 2}.get(name, 0) for name in order]
    rights = [2 * {"V": 1, "a": 2}.get(name, 0) for name in order]
    classes = [struct.pack(f">HH{len(order)}H", first, len(order), *values) for values in (lefts, rights)]
    left = 14 + len(grid)
    right = left + len(classes[0])
    length = right + len(classes[1])
    table = DefaultTable("kern")
    table.data = struct.pack(">HHHHHHHHH", 0, 1, 0, length, 0x0201, 6, left, right, 14) + grid + b"".join(classes)
    return table


def draw(pen, name, glyphs):
    _, width, height = glyphs[name]
    if height == 0:
        return
    pen.moveTo((40, 0))
    pen.lineTo((40, height))
    if name in ("a", "e", "o", "c", "acutecomb"):
        # A curved top, so that outlines are not all straight
        curve = pen.qCurveTo if isinstance(pen, TTGlyphPen) else None
        if curve:
            curve((width // 2, height + 40), (width - 40, height))
        else:
            pen.curveTo((width // 3, height + 30), (width * 2 // 3, height + 30), (width - 40, height))
    else:
        pen.lineTo((width - 40, height))
    pen.lineTo((width - 40, 0))
    pen.closePath()


def build(truetype, features=features, suffix="", cmap=cmap, variants=None, glyphs=glyphs):
    builder = FontBuilder(1000, isTTF=truetype)
    builder.setupGlyphOrder(list(glyphs))
    builder.setupCharacterMap(cmap, uvs=variants)
    drawn = {}
    for name, (_, width, _) in glyphs.items():
        pen = TTGlyphPen(glyphs) if truetype else T2CharStringPen(width, None)
        if truetype and name == "eacute":
            pen.addComponent("e", (1, 0, 0, 1, 0, 0))
            pen.addComponent("acutecomb", (1, 0, 0, 1, 150, 20))
        else:
            draw(pen, name, glyphs)
        drawn[name] = pen.glyph() if truetype else pen.getCharString()
    name = ("Boxes" if truetype else "Boxes Cubic") + suffix
    if truetype:
        builder.setupGlyf(drawn)
    else:
        builder.setupCFF(f"{name.replace(' ', '')}-Medium", {"FullName": f"{name} Medium"}, drawn, {})
    left = {glyph: 40 if height else 0 for glyph, (_, _, height) in glyphs.items()}
    builder.setupHorizontalMetrics({glyph: (width, left[glyph]) for glyph, (_, width, _) in glyphs.items()})
    builder.setupHorizontalHeader(ascent=800, descent=-200, lineGap=90)
    builder.setupNameTable(
        {
            "familyName": name,
            "styleName": "Medium",
            "fullName": f"{name} Medium",
            "psName": name.replace(" ", "") + "-Medium",
        }
    )
    builder.setupOS2(usWeightClass=500, sCapHeight=700, sxHeight=480, usWinAscent=850, usWinDescent=220)
    builder.setupPost(italicAngle=0)
    builder.setupHead(unitsPerEm=1000, created=3786912000, modified=3786912000)
    builder.font.recalcTimestamp = False
    addOpenTypeFeaturesFromString(builder.font, features)
    return builder.font


def build_tall(truetype):
    cmap = {ord(char): name for name, (chars, _, _) in tall_glyphs.items() for char in chars}
    font = build(truetype, tall, " Tall", cmap, glyphs=tall_glyphs)
    metrics = {name: tall_metrics.get(name, (1000, 60)) for name in tall_glyphs}
    builder = FontBuilder(font=font)
    builder.setupVerticalMetrics(metrics)
    builder.setupVerticalHeader(ascent=500, descent=-500)
    if not truetype:
        builder.setupVerticalOrigins({"san": 900}, 880)
    font["head"].created = font["head"].modified = 3786912000
    font.recalcTimestamp = False
    return font


build(True).save(f"{out}/boxes.ttf")
build(False).save(f"{out}/boxes.otf")
build(True, joined, " Joined").save(f"{out}/boxes-joined.ttf")
build(True, unplaced, " Unplaced").save(f"{out}/boxes-unplaced.ttf")
build(False, unplaced, " Unplaced").save(f"{out}/boxes-unplaced.otf")
build(True, raised, " Raised").save(f"{out}/boxes-raised.ttf")
build_tall(True).save(f"{out}/boxes-tall.ttf")
build_tall(False).save(f"{out}/boxes-tall.otf")
variants = [(ord("a"), 0xFE00, "a.sc"), (ord("e"), 0xFE00, None), (ord("x"), 0xFE01, "x.alt1")]
font = build(True, older, " Older", {**cmap, 0x2044: "slash"}, variants)
font["kern"] = class_kerning()
font.save(f"{out}/boxes-older.ttf")
for source, flavor in (("ttf", "woff"), ("ttf", "woff2"), ("otf", "woff2")):
    font = TTFont(f"{out}/boxes.{source}", recalcTimestamp=False)
    font.flavor = flavor
    if flavor == "woff2" and source == "ttf":
        font.flavorData = WOFF2FlavorData(transformedTables={"glyf", "loca", "hmtx"})
    font.save(f"{out}/boxes{'-cubic' if source == 'otf' else ''}.{flavor}")
collection = TTCollection()
collection.fonts = [TTFont(f"{out}/boxes.ttf", recalcTimestamp=False), TTFont(f"{out}/boxes.otf", recalcTimestamp=False)]
collection.save(f"{out}/boxes.ttc")

unplaced_cases = [
    ["x\u0301 A\u0301 l\u0301", {}, "en"],
    ["x\u0301\u0301 x\u0323\u0323\u0301 x\u0323\u0301\u0323", {}, "en"],
    # Both parts of a ligature, and a mark at the start
    ["fi\u0301 f\u0301i", {}, "en"],
    ["\u0301x", {}, "en"],
]
cases = {
    "boxes.ttf": [
        ["AVATA", {}, "en"],
        ["AVA", {"kern": False}, "en"],
        ["office affa fl", {}, "en"],
        ["office", {"liga": False}, "en"],
        ["f\u200cfi", {}, "en"],
        ["coe coex", {}, "en"],
        ["a1 a2", {"smcp": True, "tnum": True}, "en"],
        ["xx", {"salt": 2}, "en"],
        ["fi", {}, "tr"],
        ["\u0432", {}, "ru"],
        ["\u0432", {}, "sr"],
        ["e\u0301 x\u0301", {}, "en"],
        ["x\u0301\u0301 x\u0323\u0301", {}, "en"],
        ["i\u0301", {}, "en"],
        ["fi\u0301 f\u0301i", {"ccmp": False}, "en"],
        ["Ta fo", {}, "en"],
    ],
    "boxes-joined.ttf": [
        ["aeo oea", {}, "en"],
        ["cxxc", {}, "en"],
        ["ae\u0301 x\u0301xc\u0301x", {}, "en"],
        ["oaxa", {"ss01": True}, "en"],
        ["aeo", {"curs": False}, "en"],
    ],
    "boxes-raised.ttf": [["ae\u0301a\u0301 xa\u0301e", {}, "en"]],
    "boxes-older.ttf": [
        ["AVAT TaTV aA", {}, "en"],
        ["a\ufe00 e\ufe00 x\ufe00 x\ufe01 a\ufe01", {}, "en"],
        ["11\u204422 1 2 1\u2044 \u20442", {}, "en"],
    ],
    "boxes-unplaced.ttf": unplaced_cases,
    "boxes-unplaced.otf": unplaced_cases,
}
expected = []
for file, text, wanted, language in [(file, *case) for file, own in cases.items() for case in own]:
    font = hb.Font(hb.Face(hb.Blob.from_file_path(f"{out}/{file}")))
    buffer = hb.Buffer()
    buffer.add_str(text)
    buffer.guess_segment_properties()
    buffer.language = language
    hb.shape(font, buffer, wanted)
    shaped = []
    x = 0
    for info, position in zip(buffer.glyph_infos, buffer.glyph_positions):
        # Characters that never show leave an empty glyph, which draws nothing
        if not (names[info.codepoint] == "space" and position.x_advance == 0):
            shaped.append([names[info.codepoint], x + position.x_offset, position.y_offset])
        x += position.x_advance
    expected.append(
        {"font": file, "text": text, "features": wanted, "language": language, "glyphs": shaped, "width": x}
    )
vertical = []
for file in ("boxes-tall.ttf", "boxes-tall.otf"):
    font = hb.Font(hb.Face(hb.Blob.from_file_path(f"{out}/{file}")))
    for text, wanted in [
        ("\u4e00\u4e09\u3001\u3053\u4e00", {}),
        ("\u4e09\u4e00", {}),
        ("\u4e09\u4e00", {"vkrn": True}),
        ("\u3001\uff08", {"vert": False}),
        ("aTfi", {}),
    ]:
        buffer = hb.Buffer()
        buffer.add_str(text)
        buffer.guess_segment_properties()
        buffer.direction = "ttb"
        hb.shape(font, buffer, wanted)
        shaped = []
        y = 0
        for info, position in zip(buffer.glyph_infos, buffer.glyph_positions):
            name = list(tall_glyphs)[info.codepoint]
            shaped.append([name, position.x_offset, y + position.y_offset])
            y += position.y_advance
        vertical.append({"font": file, "text": text, "features": wanted, "glyphs": shaped, "height": -y})
with open(f"{out}/shaped.json", "w") as file:
    json.dump({"names": list(tall_glyphs), "cases": expected, "vertical": vertical}, file, indent=1, ensure_ascii=True)
    file.write("\n")
