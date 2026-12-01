# /// script
# requires-python = ">=3.10"
# dependencies = ["pillow>=10", "python-pptx>=1.0", "pyyaml>=6"]
# ///
"""Write TwinRISE-template.pptx from the TwinRISE graphic charter (WP6
brand kit, v1.0, September 2026).

  uv run make_template.py

TwinRISE has no official PowerPoint template, so this script is its
source: pandoc's default reference pptx (the layout names pandoc looks
up) with the charter's theme colours and fonts, light content slides,
dark cover and section slides, the symbol + wordmark lockup top left,
the kicker rule, the page number bottom right and the EU emblem with the
funding statement on the cover. Positions follow charter section 06
(1920 x 1080 px slide, 1 px = 0.5 pt): side margins 52 pt, chrome
bar 23 pt from the top, headline from about 100 pt. Needs Quarto (for
pandoc's reference pptx). Then `charter.py build .` as for any charter.
"""

import pathlib
import subprocess
import tempfile
import yaml
from PIL import Image
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Pt

HERE = pathlib.Path(__file__).resolve().parent
OUT = HERE / "TwinRISE-template.pptx"
COL = yaml.safe_load((HERE / "_brand.yml").read_text())["color"]["palette"]
GRANT = "101287548"
FUNDING = (
    "This project has received funding from the European Union’s Horizon"
    " Europe research and innovation programme under grant agreement No."
    f" {GRANT}."
)
# pandoc's names; the other layouts of the reference doc are dropped
KEEP = (
    "Title Slide",
    "Title and Content",
    "Section Header",
    "Two Content",
    "Comparison",
    "Content with Caption",
    "Blank",
)
DARK = ("Title Slide", "Section Header")
W, H, M = 960, 540, 52  # slide and side margin, pt
HEAD, BODY, MONO = "Montserrat ExtraBold", "Open Sans", "Space Mono"


def hexc(name):
    return COL[name].lstrip("#")


def fill(el, colour):
    """Solid text fill on a run or level property element."""
    for old in el.findall(qn("a:solidFill")):
        el.remove(old)
    sf = el.makeelement(qn("a:solidFill"), {})
    sf.append(sf.makeelement(qn("a:srgbClr"), {"val": hexc(colour)}))
    el.insert(0, sf)


def level(txbody, n=1):
    """lvl<n>pPr of a placeholder's list style, created when missing."""
    lst = txbody.find(qn("a:lstStyle"))
    if lst is None:
        lst = txbody.makeelement(qn("a:lstStyle"), {})
        txbody.insert(1, lst)
    lvl = lst.find(qn(f"a:lvl{n}pPr"))
    if lvl is None:
        lvl = lst.makeelement(qn(f"a:lvl{n}pPr"), {})
        lst.append(lvl)
    return lvl


def style(
    ph,
    size=None,
    colour=None,
    face=None,
    bold=None,
    align=None,
    anchor=None,
    spc=None,
    levels=1,
):
    """Text style of a layout placeholder, on its first `levels` list
    levels."""
    tb = ph._element.find(qn("p:txBody"))
    for n in range(1, levels + 1):
        lvl = level(tb, n)
        if align:
            lvl.set("algn", align)
        rpr = lvl.find(qn("a:defRPr"))
        if rpr is None:
            rpr = lvl.makeelement(qn("a:defRPr"), {})
            lvl.append(rpr)
        if size:
            rpr.set("sz", str(int(size * 100)))
        if bold is not None:
            rpr.set("b", "1" if bold else "0")
        if spc is not None:
            rpr.set("spc", str(int(spc)))
        if colour:
            fill(rpr, colour)
        if face:
            for old in rpr.findall(qn("a:latin")):
                rpr.remove(old)
            rpr.append(rpr.makeelement(qn("a:latin"), {"typeface": face}))
    if anchor:
        ph.text_frame.vertical_anchor = anchor


def box(ph, x, y, w, h):
    ph.left, ph.top, ph.width, ph.height = Pt(x), Pt(y), Pt(w), Pt(h)


def scratch(p, lay):
    """Shapes cannot be added to a layout: draw them on a scratch slide
    and move them over."""
    return p.slides.add_slide(lay)


def drop_scratch(p):
    ids = p.slides._sldIdLst
    for sid in list(ids):
        p.part.drop_rel(sid.rId)
        ids.remove(sid)


def picture(p, lay, path, x, y, h, name):
    """Picture on a layout, h pt high, the image's relationship on the
    layout part."""
    im = Image.open(path)
    s = scratch(p, lay)
    pic = s.shapes.add_picture(str(path), Pt(x), Pt(y), height=Pt(h))
    pic.name = name
    _, rid = lay.part.get_or_add_image_part(str(path))
    pic._element.find(".//" + qn("a:blip")).set(qn("r:embed"), rid)
    lay.shapes._spTree.append(pic._element)
    drop_scratch(p)
    return im.size


def text(
    p,
    lay,
    x,
    y,
    w,
    h,
    runs,
    name,
    size,
    face=None,
    align=None,
    anchor=MSO_ANCHOR.TOP,
):
    """Static text on a layout: runs of (text, colour, bold, tracking in
    1/100 pt)."""
    s = scratch(p, lay)
    tb = s.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for k in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, k, 0)
    para = tf.paragraphs[0]
    if align:
        para.alignment = align
    for t, colour, bold, spc in runs:
        r = para.add_run()
        r.text = t
        r.font.size = Pt(size)
        r.font.bold = bold
        if face:
            r.font.name = face
        rpr = r._r.get_or_add_rPr()
        fill(rpr, colour)
        if spc:
            rpr.set("spc", str(spc))
    lay.shapes._spTree.append(tb._element)
    drop_scratch(p)


def rule(p, lay, x, y, w, h, colour, name):
    s = scratch(p, lay)
    r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
    r.name = name
    r.fill.solid()
    r.fill.fore_color.rgb = RGBColor.from_string(hexc(colour))
    r.line.fill.background()
    r.shadow.inherit = False
    lay.shapes._spTree.insert(2, r._element)
    drop_scratch(p)


def lockup(p, lay, dark, logo):
    """Symbol + TWIN RISE wordmark, top left (charter 01: symbol 2.2 x
    the wordmark cap height, gap 0.3 x the symbol height; Space Mono
    Bold, tracked +18 %; TWIN blue and RISE green deep, white and green
    on dark)."""
    size, sym = 11, 22
    w, h = picture(p, lay, logo, M, 23 - sym / 2 + 3, sym, "TwinRISE symbol")
    x = M + sym * w / h + 0.3 * sym
    text(
        p,
        lay,
        x,
        23 - 4,
        140,
        16,
        [
            ("TWIN", "paper" if dark else "blue", True, int(size * 18)),
            ("RISE", "green" if dark else "green-deep", True, int(size * 18)),
        ],
        "TwinRISE wordmark",
        size,
        face=MONO,
        anchor=MSO_ANCHOR.MIDDLE,
    )


def trimmed_logo(tmp):
    """The supplied symbol PNG has transparent margins: crop to the
    drawing, scaled to 600 px high."""
    im = Image.open(HERE / "assets" / "twinrise_logo_hires.png")
    im = im.crop(im.getbbox())
    im = im.resize((round(im.width * 600 / im.height), 600), Image.LANCZOS)
    out = tmp / "twinrise_symbol.png"
    im.save(out)
    return out


def theme(p):
    """Theme colours and fonts of the brand kit (office/TwinRISE
    Colors.xml, Fonts.xml)."""
    part = next(
        r.target_part
        for r in p.slide_masters[0].part.rels.values()
        if r.reltype.endswith("/theme")
    )
    root = etree.fromstring(part.blob)
    cs = root.find(".//" + qn("a:clrScheme"))
    cs.set("name", "TwinRISE")
    slots = {
        "dk1": "ink",
        "lt1": None,
        "dk2": "blue",
        "lt2": "paper",
        "accent1": "blue",
        "accent2": "green",
        "accent3": "gold",
        "accent4": "green-deep",
        "accent5": "blue-2",
        "accent6": "slate",
        "hlink": "blue",
        "folHlink": "green-deep",
    }
    for tag, colour in slots.items():
        el = cs.find(qn(f"a:{tag}"))
        el.clear()
        el.append(
            el.makeelement(
                qn("a:srgbClr"),
                {"val": "FFFFFF" if colour is None else hexc(colour)},
            )
        )
    fs = root.find(".//" + qn("a:fontScheme"))
    fs.set("name", "TwinRISE")
    fs.find(qn("a:majorFont")).find(qn("a:latin")).set("typeface", HEAD)
    fs.find(qn("a:minorFont")).find(qn("a:latin")).set("typeface", BODY)
    part._blob = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True
    )


def master(p):
    """Master text styles: titles Montserrat ExtraBold 30 pt ink
    (charter 04: slide title 52-62 px at 1920 px), body Open Sans
    16 pt ink with green deep bullets. Charter 04 gives body 22-27 px
    (11-13.5 pt); 16 pt keeps card, step and tile text readable on a
    projector."""
    m = p.slide_masters[0]
    m.background.fill.solid()
    m.background.fill.fore_color.rgb = RGBColor.from_string(hexc("paper"))
    tx = m._element.find(qn("p:txStyles"))
    t = tx.find(qn("p:titleStyle")).find(qn("a:lvl1pPr"))
    t.set("algn", "l")
    rpr = t.find(qn("a:defRPr"))
    rpr.set("sz", "3000")
    rpr.set("b", "0")
    rpr.set("spc", "-50")
    fill(rpr, "ink")
    sizes = {1: 1600, 2: 1400, 3: 1200, 4: 1200, 5: 1200}
    body = tx.find(qn("p:bodyStyle"))
    for n, sz in sizes.items():
        lvl = body.find(qn(f"a:lvl{n}pPr"))
        r = lvl.find(qn("a:defRPr"))
        r.set("sz", str(sz))
        fill(r, "ink")
        for old in lvl.findall(qn("a:buClr")):
            lvl.remove(old)
        bc = lvl.makeelement(qn("a:buClr"), {})
        bc.append(bc.makeelement(qn("a:srgbClr"), {"val": hexc("green-deep")}))
        lvl.insert(0, bc)


def drop_layouts(p):
    m = p.slide_masters[0]
    ids = m._element.find(qn("p:sldLayoutIdLst"))
    for lay in list(m.slide_layouts):
        if lay.name not in KEEP:
            rid = next(
                i.get(qn("r:id"))
                for i in ids
                if m.part.related_part(i.get(qn("r:id"))) is lay.part
            )
            ids.remove(next(i for i in ids if i.get(qn("r:id")) == rid))
            m.part.drop_rel(rid)


def phs(lay):
    return {ph.name: ph for ph in lay.placeholders}


def footer(lay, dark):
    """Footer left and page number right, Space Mono 8.5 pt, 22 pt from
    the bottom; the date box goes."""
    by = phs(lay)
    for name, ph in by.items():
        if name.startswith("Date"):
            ph._element.getparent().remove(ph._element)
        elif name.startswith("Footer"):
            box(ph, M, H - 38, 600, 18)
            style(
                ph,
                8.5,
                "mist" if dark else "slate",
                MONO,
                align="l",
                anchor=MSO_ANCHOR.MIDDLE,
            )
        elif name.startswith("Slide Number"):
            box(ph, W - M - 100, H - 38, 100, 18)
            style(
                ph,
                8.5,
                "mist" if dark else "slate",
                MONO,
                align="r",
                anchor=MSO_ANCHOR.MIDDLE,
            )


def build():
    with tempfile.TemporaryDirectory() as d:
        tmp = pathlib.Path(d)
        base = tmp / "reference.pptx"
        subprocess.run(
            [
                "quarto",
                "pandoc",
                "-o",
                str(base),
                "--print-default-data-file",
                "reference.pptx",
            ],
            check=True,
        )
        logo = trimmed_logo(tmp)
        p = Presentation(base)
        drop_scratch(p)  # the reference doc ships sample slides
        p.slide_width, p.slide_height = Pt(W), Pt(H)
        theme(p)
        master(p)
        drop_layouts(p)
        for mph in p.slide_masters[0].placeholders:
            mph._element.getparent().remove(
                mph._element
            )  # every layout sets its own boxes
        lays = {lay.name: lay for lay in p.slide_masters[0].slide_layouts}
        for name, lay in lays.items():
            dark = name in DARK
            lay.background.fill.solid()
            lay.background.fill.fore_color.rgb = RGBColor.from_string(
                hexc("ink" if dark else "paper")
            )
            footer(lay, dark)
            lockup(p, lay, dark, logo)
            by = phs(lay)
            title = next(
                (ph for n, ph in by.items() if n.startswith("Title")), None
            )
            if name == "Title Slide":
                # bottom-anchored: the three formats grow a long title
                # upwards, the eyebrow sits above it
                box(title, M, 120, 600, 180)
                style(title, 54, "paper", anchor=MSO_ANCHOR.BOTTOM)
                sub = by["Subtitle 2"]
                box(sub, M, 306, 600, 90)
                style(sub, 18, "green", BODY, align="l", anchor=MSO_ANCHOR.TOP)
                picture(p, lay, logo, 668, 120, 250, "TwinRISE symbol large")
                # EU emblem, negative version on the dark ground, with
                # the funding statement (GA Article 17)
                ew, eh = Image.open(HERE / "assets" / "eu_funded_neg.png").size
                picture(
                    p,
                    lay,
                    HERE / "assets" / "eu_funded_neg.png",
                    M,
                    470,
                    36,
                    "EU emblem",
                )
                x = M + 36 * ew / eh + 24
                text(
                    p,
                    lay,
                    x,
                    470,
                    W - M - x,
                    36,
                    [(FUNDING, "mist", False, 0)],
                    "Funding statement",
                    9,
                    face=BODY,
                    anchor=MSO_ANCHOR.MIDDLE,
                )
                for n in [
                    n for n in by if n.startswith(("Footer", "Slide Number"))
                ]:
                    by[n]._element.getparent().remove(by[n]._element)
                continue
            if name == "Section Header":
                rule(p, lay, M, 222, 17, 1.5, "green", "Kicker rule")
                # one line high and bottom-anchored, as beamer and
                # revealjs place it: a long title grows upwards
                box(title, M, 232, 760, 56)
                style(title, 44, "paper", anchor=MSO_ANCHOR.BOTTOM)
                # the reference doc sets section titles in capitals;
                # charter 04: sentence case, never all-caps
                for rpr in title._element.iter(qn("a:defRPr")):
                    rpr.attrib.pop("cap", None)
                body = by["Text Placeholder 2"]
                box(body, M, 300, 760, 60)
                style(body, 16, "green", BODY, anchor=MSO_ANCHOR.TOP)
                continue
            # title boxes one line high: revealjs and beamer centre the
            # title in its box
            if title is not None:
                rule(p, lay, M, 92, 17, 1.5, "green", "Kicker rule")
            content = [
                ph for n, ph in by.items() if n.startswith(("Content", "Text"))
            ]
            if name == "Title and Content":
                box(title, M, 100, W - 2 * M, 44)
                box(content[0], M, 176, W - 2 * M, 300)
            elif name == "Two Content":
                box(title, M, 100, W - 2 * M, 44)
                box(content[0], M, 176, 416, 300)
                box(content[1], W - M - 416, 176, 416, 300)
            elif name == "Comparison":
                box(title, M, 100, W - 2 * M, 44)
                heads = [ph for ph in content if ph.name.startswith("Text")]
                bodies = [
                    ph for ph in content if ph.name.startswith("Content")
                ]
                for i, (hd, bd) in enumerate(zip(heads, bodies)):
                    x = M if i == 0 else W - M - 416
                    box(hd, x, 172, 416, 28)
                    style(
                        hd,
                        15,
                        "blue",
                        "Montserrat",
                        bold=True,
                        anchor=MSO_ANCHOR.BOTTOM,
                    )
                    box(bd, x, 206, 416, 270)
            elif name == "Content with Caption":
                box(title, M, 100, 300, 110)
                style(title, 24)
                cap = next(ph for ph in content if ph.name.startswith("Text"))
                obj = next(
                    ph for ph in content if ph.name.startswith("Content")
                )
                box(cap, M, 220, 300, 256)
                style(cap, 12, "slate", BODY)
                box(obj, 380, 100, W - M - 380, 376)
            if title is not None:
                style(title, anchor=MSO_ANCHOR.TOP)
        p.save(OUT)
    print(f"wrote {OUT}")


if __name__ == "__main__":
    build()
