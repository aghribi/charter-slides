# /// script
# requires-python = ">=3.10"
# dependencies = [
#     "numpy>=1.26",
#     "pillow>=10",
#     "python-pptx>=1.0",
#     "pyyaml>=6",
#     "resvg-py>=0.5",
# ]
# ///
"""Project graphical charter for Quarto decks (pptx, beamer, revealjs)
built from the project's own pptx template.

  charter.py build <charter_dir>
      template + _brand.yml + charter.yml -> <charter_dir>/build/
  charter.py deck <charter_dir> <deck_dir>
      install or refresh the charter extension in a deck, write its
      _quarto.yml; a folder without slides.qmd gets the starter deck
  charter.py lead <charter_dir>
      refresh backgrounds/lead.png from content.png (no PowerPoint)
  charter.py reference [<deck.qmd>]
      deck _reference.pptx with the deck footer filled (pre-render
      step; the charter comes from `charter:` in the deck's _quarto.yml)

`build` needs PowerPoint (macOS) and poppler; a deck only needs Quarto
and uv. The extension carries what a render reads (charter files,
geometry, reference pptx, the render tools), so a deck folder renders on
any machine.

The pptx template is the source of truth: its master and layouts are
rendered by PowerPoint into the backgrounds that Beamer and revealjs
use, and its placeholder geometry sets where titles, body and footer sit
in every format.
"""

import argparse
import copy
import pathlib
import re
import shutil
import subprocess
import sys
import yaml
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.oxml.slide import CT_NotesMaster
from pptx.parts.slide import SlideLayoutPart
from pptx.util import Pt

HERE = pathlib.Path(__file__).resolve().parent
NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}
RID_NS = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
)
ROLES = ("title", "section", "content", "plain")
# scripts a render runs (or the author lints with), copied into each
# extension
RENDER_TOOLS = (
    "charter.py",
    "diagram.py",
    "talks.py",
    "pptx_components.py",
    "pptx_links.py",
    "check_deck.py",
)
# layouts pandoc looks up by name in a reference doc
PANDOC_LAYOUTS = (
    "Title Slide",
    "Title and Content",
    "Section Header",
    "Two Content",
    "Comparison",
    "Content with Caption",
    "Blank",
)
JUSTIFY = {
    "l": "flex-start",
    "ctr": "center",
    "r": "flex-end",
    "just": "flex-start",
    "dist": "flex-start",
}
FOOTER_TYPES = {
    PP_PLACEHOLDER.DATE: "left",
    PP_PLACEHOLDER.FOOTER: "center",
    PP_PLACEHOLDER.SLIDE_NUMBER: "right",
}


def load(cdir):
    cfg = yaml.safe_load((cdir / "charter.yml").read_text())
    brand = yaml.safe_load((cdir / "_brand.yml").read_text())
    # the name becomes a directory, a Quarto format id and part of
    # generated LaTeX and scss
    if not re.fullmatch(r"[A-Za-z0-9_-]+", str(cfg.get("name", ""))):
        sys.exit(
            f"charter.yml: name {cfg.get('name')!r} must match [A-Za-z0-9_-]+"
        )
    return cfg, brand


def deck_charter(ddir):
    """Charter bundled in a deck's extension (`charter:` in
    _quarto.yml): cfg, brand, geometry, extension dir."""
    proj = yaml.safe_load((ddir / "_quarto.yml").read_text()) or {}
    ext = ddir / str(
        proj.get("charter")
        or sys.exit(
            f"{ddir}/_quarto.yml: no `charter:` key, run `charter.py deck` "
            "again"
        )
    )
    if not (ext / "charter" / "geometry.yml").exists():
        sys.exit(
            f"{ext}: no bundled charter, run `charter.py deck <charter> "
            f"{ddir}` again"
        )
    cfg, brand = load(ext / "charter")
    return (
        cfg,
        brand,
        yaml.safe_load((ext / "charter" / "geometry.yml").read_text()),
        ext,
    )


def drop_slides(p):
    for sldId in list(p.slides._sldIdLst):
        p.part.drop_rel(sldId.rId)
        p.slides._sldIdLst.remove(sldId)


# presentation-level parts pandoc copies from a reference doc; it keeps
# the reference's rels file but drops every other part (customXml,
# handout master, revision and author logs, Google metadata), and
# PowerPoint then refuses to open the deck
PANDOC_KEEPS = (
    "/slide",
    "/slideMaster",
    "/notesMaster",
    "/theme",
    "/presProps",
    "/viewProps",
    "/tableStyles",
    "/font",
)


def save_reference(p, path):
    # pandoc numbers speaker-notes pages from the notes master's
    # slide-number field; a template whose notes master has none gets
    # the standard one
    nm = p.notes_master
    if b'type="slidenum"' not in nm.part.blob:
        nm.part._element = CT_NotesMaster.new_default()
    drop = {
        rId
        for rId, rel in p.part.rels.items()
        if not rel.reltype.endswith(PANDOC_KEEPS)
    }
    # elements pointing at dropped parts go too (handout master list,
    # Google slidesCustomData in an extLst)
    rid = (
        "{http://schemas.openxmlformats.org/officeDocument/2006/"
        "relationships}id"
    )
    for el in [e for e in p.part._element.iter() if e.get(rid) in drop]:
        ext = next(
            (a for a in el.iterancestors() if a.tag == f"{{{NS['p']}}}ext"),
            None,
        )
        target = (
            ext
            if ext is not None
            else (
                el.getparent() if el.getparent().tag.endswith("IdLst") else el
            )
        )
        target.getparent().remove(target)
    for rId in drop:
        p.part.drop_rel(rId)
    p.save(path)


def first_level(el):
    """The shape's lstStyle/lvl1pPr, created when missing."""

    def a(tag):
        return f"{{{NS['a']}}}{tag}"

    body = el.find(".//p:txBody", NS)
    lst = body.find("a:lstStyle", NS)
    if lst is None:
        lst = body.makeelement(a("lstStyle"), {})
        body.insert(1, lst)  # after bodyPr
    lvl = lst.find("a:lvl1pPr", NS)
    if lvl is None:
        lvl = lst.makeelement(a("lvl1pPr"), {})
        lst.insert(0, lvl)
    return lvl


def set_text_color(el, hex_):
    """Every solid text fill of a shape becomes hex_, and its first
    level gets one too: text put in later (a deck footer) and the
    geometry read it there."""

    def a(tag):
        return f"{{{NS['a']}}}{tag}"

    fills = list(el.iterfind(".//a:solidFill", NS))
    lvl = first_level(el)
    rpr = lvl.find("a:defRPr", NS)
    if rpr is None:
        rpr = lvl.makeelement(a("defRPr"), {})
        lvl.append(rpr)
    if rpr.find("a:solidFill", NS) is None:
        fills.append(rpr.makeelement(a("solidFill"), {}))
        rpr.insert(
            1 if rpr.find("a:ln", NS) is not None else 0, fills[-1]
        )
    for sf in fills:
        sf.clear()
        sf.append(sf.makeelement(f"{{{NS['a']}}}srgbClr", {"val": hex_}))


def restyle(p, layouts, cfg, brand):
    """charter.yml `master:` and `restyle:` edit a template copy: master
    body text colour; per layout background, shape removal, placeholder
    width or box, placeholder type, text colour and anchor, font size
    and weight, alignment, picture opacity, added bars and static
    text.
    Bars are drawn on a scratch slide and moved into the layout:
    python-pptx cannot add shapes to a layout."""
    col = colors(brand)
    master = cfg.get("master") or {}
    if "body_color" in master:
        for sf in p.slide_masters[0]._element.iterfind(
            ".//p:txStyles/p:bodyStyle//a:solidFill", NS
        ):
            sf.clear()
            sf.append(
                sf.makeelement(
                    f"{{{NS['a']}}}srgbClr", {"val": col[master["body_color"]]}
                )
            )
    for r in cfg.get("restyle") or []:
        lay = layouts[r["layout"]]
        byname = {s.name: s for s in lay.shapes}
        # `@title`, `@body`, `@body2`: placeholders by role, for
        # templates whose shape names repeat
        bodies = 0
        for s in lay.placeholders:
            t = s.placeholder_format.type
            if t in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
                byname["@title"] = s
            elif t == PP_PLACEHOLDER.BODY:
                bodies += 1
                byname["@body" if bodies == 1 else f"@body{bodies}"] = s
        if "background" in r:
            lay.background.fill.solid()
            lay.background.fill.fore_color.rgb = RGBColor.from_string(
                col[r["background"]]
            )
        for name in r.get("remove", []):
            byname[name]._element.getparent().remove(byname[name]._element)
        for name, kind in (r.get("placeholder") or {}).items():
            # the placeholder type pandoc looks for: `content` (no
            # type), `title` and `subtitle` (title slide), `date`, or
            # `footer` (a static footer text becomes the footer, so the
            # deck footer fills it)
            nvpr = byname[name]._element.find(".//p:nvPr", NS)
            old = nvpr.find("p:ph", NS)
            attrs = dict(old.attrib) if old is not None else {}
            if old is not None:
                nvpr.remove(old)
            attrs.pop("type", None)
            if kind == "footer":
                attrs = {"type": "ftr", "sz": "quarter", "idx": "11"}
            elif kind in PH_KINDS:
                attrs["type"] = PH_KINDS[kind]
            elif kind != "content":
                sys.exit(f"placeholder {name!r}: unknown type {kind!r}")
            if kind in ("content", "subtitle"):
                # slides inherit from the layout placeholder with the
                # same idx; pandoc and pptx_components use 1
                attrs["idx"] = "1"
            nvpr.insert(0, nvpr.makeelement(f"{{{NS['p']}}}ph", attrs))
        for name, w in (r.get("width") or {}).items():
            byname[name].width = Pt(w)
        for name, (x, y, w, h) in (r.get("box") or {}).items():
            (
                byname[name].left,
                byname[name].top,
                byname[name].width,
                byname[name].height,
            ) = Pt(x), Pt(y), Pt(w), Pt(h)
        for name, al in (
            r.get("align") or {}
        ).items():  # l, ctr, r on the first level of the shape's text
            first_level(byname[name]._element).set("algn", al)
            for ppr in byname[name]._element.iterfind(".//a:p/a:pPr", NS):
                ppr.set("algn", al)
        for name, c in (r.get("color") or {}).items():
            set_text_color(byname[name]._element, col[c])
        for name, anchor in (r.get("anchor") or {}).items():
            # t, ctr, b: where the text sits in its box; beamer and
            # revealjs put titles on the bottom of theirs
            byname[name]._element.find(".//a:bodyPr", NS).set(
                "anchor", anchor
            )
        for name, f in (
            r.get("font") or {}
        ).items():  # {size: pt, bold: bool} on the first level
            lvl = first_level(byname[name]._element)
            rpr = lvl.find("a:defRPr", NS)
            if rpr is None:
                rpr = lvl.makeelement(f"{{{NS['a']}}}defRPr", {})
                lvl.append(rpr)
            if "size" in f:
                rpr.set("sz", str(int(f["size"] * 100)))
            if "bold" in f:
                rpr.set("b", "1" if f["bold"] else "0")
        for name, opacity in (r.get("fade") or {}).items():
            blip = byname[name]._element.find(".//a:blip", NS)
            blip.append(
                blip.makeelement(
                    f"{{{NS['a']}}}alphaModFix",
                    {"amt": str(int(opacity * 1000))},
                )
            )
        for bar in r.get("add", []):
            tmp = p.slides.add_slide(lay)
            if "text" in bar:  # static text, e.g. a funding statement
                tb = tmp.shapes.add_textbox(
                    *(Pt(bar[k]) for k in ("x", "y", "w", "h"))
                )
                tf = tb.text_frame
                tf.word_wrap = True
                for k in (
                    "margin_left",
                    "margin_right",
                    "margin_top",
                    "margin_bottom",
                ):
                    setattr(tf, k, 0)
                run = tf.paragraphs[0].add_run()
                run.text = bar["text"]
                run.font.size = Pt(bar.get("size", 10))
                run.font.bold = bar.get("bold", False)
                run.font.color.rgb = RGBColor.from_string(
                    col[bar.get("color", "foreground")]
                )
                lay.shapes._spTree.append(tb._element)
                drop_slides(p)
                continue
            kind = (
                MSO_SHAPE.ROUNDED_RECTANGLE
                if bar.get("radius")
                else MSO_SHAPE.RECTANGLE
            )
            shp = tmp.shapes.add_shape(
                kind, *(Pt(bar[k]) for k in ("x", "y", "w", "h"))
            )
            if bar.get("radius"):
                shp.adjustments[0] = bar["radius"] / min(bar["w"], bar["h"])
            shp.line.fill.background()
            shp.shadow.inherit = False
            stops = [RGBColor.from_string(col[c]) for c in bar["fill"]]
            if len(stops) == 1:
                shp.fill.solid()
                shp.fill.fore_color.rgb = stops[0]
            else:  # top to bottom
                shp.fill.gradient()
                shp.fill.gradient_angle = 90
                for st, c in zip(shp.fill.gradient_stops, stops):
                    st.color.rgb = c
            lay.shapes._spTree.insert(
                2, shp._element
            )  # behind the placeholders
            drop_slides(p)


# `placeholder:` kinds in charter.yml and the type pandoc looks for
PH_KINDS = {"title": "ctrTitle", "subtitle": "subTitle", "date": "dt"}
# placeholders of the layouts pandoc needs, as in its reference.pptx:
# content boxes carry no type, text boxes (headers, captions) are body
CLONE_SLOTS = {
    "Two Content": ("content", "content"),
    "Comparison": ("text", "content", "text", "content"),
    "Content with Caption": ("content", "text"),
}


def clone_layout(p, src, name, boxes):
    """Copy of layout `src` named `name`, its body placeholder replaced
    by one placeholder per box, typed as pandoc expects (CLONE_SLOTS).
    The copy keeps the source's pictures, background and footer."""
    slots = CLONE_SLOTS.get(name) or sys.exit(
        f"clone {name!r}: only {', '.join(CLONE_SLOTS)} can be cloned"
    )
    if len(boxes) != len(slots):
        sys.exit(f"clone {name!r}: {len(slots)} boxes, in pandoc's order")
    master = p.slide_masters[0]
    pkg = master.part.package
    part = SlideLayoutPart.load(
        pkg.next_partname("/ppt/slideLayouts/slideLayout%d.xml"),
        src.part.content_type,
        pkg,
        src.part.blob,
    )
    remap = {}
    for rid, rel in src.part.rels.items():
        if not rel.is_external:
            remap[rid] = part.relate_to(rel.target_part, rel.reltype)
    el = part._element
    for node in el.iter():
        for k, v in node.attrib.items():
            if k.startswith("{%s}" % RID_NS) and v in remap:
                node.set(k, remap[v])
    el.find("p:cSld", NS).set("name", name)
    body = next(
        sp
        for sp in el.iterfind(".//p:sp", NS)
        if (ph := sp.find(".//p:nvPr/p:ph", NS)) is not None
        and ph.get("type") in (None, "body", "obj")
    )
    ids = [int(c.get("id")) for c in el.iterfind(".//p:cNvPr", NS)]
    for i, (slot, (x, y, w, h)) in enumerate(zip(slots, boxes), 1):
        sp = copy.deepcopy(body)
        ph = sp.find(".//p:nvPr/p:ph", NS)
        for k in ("type", "idx", "sz"):
            ph.attrib.pop(k, None)
        if slot == "text":
            ph.set("type", "body")
        ph.set("idx", str(i))
        nv = sp.find(".//p:cNvPr", NS)
        nv.set("id", str(max(ids) + i))
        nv.set("name", f"{slot.title()} Placeholder {i}")
        off = sp.find(".//a:xfrm/a:off", NS)
        ext = sp.find(".//a:xfrm/a:ext", NS)
        off.set("x", str(int(Pt(x))))
        off.set("y", str(int(Pt(y))))
        ext.set("cx", str(int(Pt(w))))
        ext.set("cy", str(int(Pt(h))))
        body.addprevious(sp)
    body.getparent().remove(body)
    rid = master.part.relate_to(part, RT.SLIDE_LAYOUT)
    lst = master._element.find("p:sldLayoutIdLst", NS)
    used = [
        int(x.get("id"))
        for m in p.slide_masters
        for x in m._element.iter(f"{{{NS['p']}}}sldLayoutId")
    ] + [int(x.get("id")) for x in p.part._element.iter(
        f"{{{NS['p']}}}sldMasterId")]
    new = lst.makeelement(
        f"{{{NS['p']}}}sldLayoutId",
        {"id": str(max(used) + 1), f"{{{RID_NS}}}id": rid},
    )
    lst.append(new)
    return next(lay for lay in master.slide_layouts if lay.name == name)


def open_template(cdir, cfg, brand):
    p = Presentation(cdir / cfg["template"])
    layouts = {
        lay.name: lay for m in p.slide_masters for lay in m.slide_layouts
    }
    for name, src in (cfg.get("aliases") or {}).items():
        if name in layouts:
            sys.exit(
                f"alias {name!r}: the template already has a layout with that"
                " name"
            )
        layouts[src].name = name
        layouts[name] = layouts.pop(src)
    for name, spec in (cfg.get("clone") or {}).items():
        if name in layouts:
            sys.exit(f"clone {name!r}: the template already has it")
        layouts[name] = clone_layout(
            p, layouts[spec["from"]], name, spec["boxes"]
        )
    # titles carry idx 0 (python-pptx and pptx_components find a slide
    # title by it; some templates number it like any placeholder)
    for lay in layouts.values():
        for ph in lay._element.iterfind(".//p:nvPr/p:ph", NS):
            if ph.get("type") in ("title", "ctrTitle"):
                ph.attrib.pop("idx", None)
    drop_slides(p)
    restyle(p, layouts, cfg, brand)
    # a master that hides footers (`<p:hf ftr="0">`) would hide the deck
    # footer too
    if any(
        ph.get("type") == "ftr"
        for lay in layouts.values()
        for ph in lay._element.iterfind(".//p:nvPr/p:ph", NS)
    ):
        for m in p.slide_masters:
            for hf in m._element.iterfind(".//p:hf", NS):
                hf.attrib.pop("ftr", None)
    return p, layouts


def pt(emu):
    return round(emu / 12700, 1)


def run_props(el):
    """Size (pt) and colour of the first level of a placeholder or text
    style, when set there."""
    r = el.find(".//a:lvl1pPr/a:defRPr", NS) if el is not None else None
    if r is None:
        return {}
    out = {}
    if r.get("sz"):
        out["size"] = int(r.get("sz")) / 100
    # text fill only: effects (shadows, glows) carry their own srgbClr
    c = r.find("a:solidFill/a:srgbClr", NS)
    s = r.find("a:solidFill/a:schemeClr", NS)
    if c is not None:
        out["color"] = c.get("val")
    elif s is not None and s.get("val") in ("bg1", "lt1", "tx1", "dk1"):
        out["color"] = "FFFFFF" if s.get("val") in ("bg1", "lt1") else "000000"
    return out


def align_of(el):
    """Paragraph alignment (l, ctr, r) set on a placeholder's first
    level or first paragraph, else None."""
    if el is None:
        return None
    for path in (".//a:lstStyle/a:lvl1pPr", ".//a:p/a:pPr"):
        n = el.find(path, NS)
        if n is not None and n.get("algn"):
            return n.get("algn")
    return None


def geometry(p, layouts, cfg):
    """Placeholder boxes in points, per role, plus the text sizes of
    content slides (content layout, else master)."""
    m = p.slide_masters[0]._element
    styles = {
        k: run_props(m.find(f".//p:txStyles/p:{k}", NS))
        for k in ("titleStyle", "bodyStyle")
    }
    geo = {
        "slide": {"w": pt(p.slide_width), "h": pt(p.slide_height)},
        "title_size": styles["titleStyle"].get("size", 44),
        "body_size": styles["bodyStyle"].get("size", 28),
    }
    master_ph = {
        ph.placeholder_format.type: ph
        for ph in p.slide_masters[0].placeholders
    }
    for role in ROLES:
        g = {}
        for ph in layouts[cfg["layouts"][role]].placeholders:
            t = ph.placeholder_format.type
            box = {
                "x": pt(ph.left),
                "y": pt(ph.top),
                "w": pt(ph.width),
                "h": pt(ph.height),
            }
            box |= run_props(
                master_ph[t]._element if t in master_ph else None
            ) | run_props(ph._element)
            box |= {
                "align": align_of(ph._element)
                or align_of(master_ph[t]._element if t in master_ph else None)
                or {"left": "l", "center": "ctr", "right": "r"}.get(
                    FOOTER_TYPES.get(t), "l"
                )
            }
            if t in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
                g["title"] = box
            elif (
                t
                in (
                    PP_PLACEHOLDER.SUBTITLE,
                    PP_PLACEHOLDER.BODY,
                    PP_PLACEHOLDER.OBJECT,
                )
                and "body" not in g
            ):
                g["body"] = box
            elif t in FOOTER_TYPES:
                g[FOOTER_TYPES[t]] = box
        # title-only covers (REA): subtitle and author go in a box under
        # the title
        if "title" in g and "body" not in g:
            ti = g["title"]
            g["body"] = {
                "x": ti["x"],
                "y": ti["y"] + ti["h"] + 8,
                "w": ti["w"],
                "h": 100,
            }
        geo[role] = g
    # a size set on the content layout wins over the master's: that is
    # what PowerPoint draws
    for k in ("title", "body"):
        size = geo["content"].get(k, {}).get("size")
        if size:
            geo[f"{k}_size"] = size
    if cfg.get("mark"):
        s = next(
            s
            for s in layouts[cfg["layouts"]["content"]].shapes
            if s.name == cfg["mark"]
        )
        geo["content"]["mark"] = {
            "x": pt(s.left),
            "y": pt(s.top),
            "w": pt(s.width),
            "h": pt(s.height),
            "file": f"mark.{s.image.ext}",
        }
    return geo


def write_mark(layouts, cfg, out):
    """The content layout's mark (`mark:` in charter.yml) as an image,
    for slides that move it (`logo=`)."""
    if cfg.get("mark"):
        s = next(
            s
            for s in layouts[cfg["layouts"]["content"]].shapes
            if s.name == cfg["mark"]
        )
        (out / f"mark.{s.image.ext}").write_bytes(s.image.blob)


LEADS = {
    "lead": "foreground",
    "lead2": "primary",
}  # dark ground of each; lead2 for a lead right after another


def write_lead(brand, out, marks=()):
    """`## Title {.lead}`, the first slide of a project or part, in
    reverse contrast: the content background with its paper turned to a
    dark ground (foreground colour, or primary for lead2) and its dark
    marks (logo text) to paper; coloured marks keep their colour. Two
    grounds, so two project slides in a row differ. `marks`: (image,
    box in pt) pairs drawn over the result on a plain patch of the
    ground, for a logo whose dark-ground version is a separate file
    (the EU emblem: its blue text stays blue, unreadable on indigo)."""
    import numpy as np
    from PIL import Image

    c = colors(brand)

    def rgb(k):
        return np.array([int(c[k][i : i + 2], 16) for i in (0, 2, 4)], float)

    paper, ink = rgb("background"), rgb("foreground")
    im = np.asarray(Image.open(out / "content.png").convert("RGB"), float)
    lum = im @ [0.299, 0.587, 0.114]
    chroma = (
        im.max(axis=2) - im.min(axis=2)
    ) / 255  # not HSV saturation: dark navy ink would count as colour
    w = np.clip(chroma * 4 - 0.3, 0, 1)[
        ..., None
    ]  # coloured marks keep their colour
    t = np.clip(
        (paper @ [0.299, 0.587, 0.114] - lum)
        / (paper @ [0.299, 0.587, 0.114] - ink @ [0.299, 0.587, 0.114]),
        0,
        1,
    )[..., None]
    for name, ground in LEADS.items():
        grey = rgb(ground) + t * (
            paper - rgb(ground)
        )  # paper -> ground, ink -> paper
        lead = Image.fromarray(
            np.clip(w * im + (1 - w) * grey, 0, 255).astype("uint8")
        )
        k = lead.width / 720  # px per pt: slides are 720 x 405 pt
        for src, (x, y, bw, bh) in marks:
            box = [round(v * k) for v in (x, y, x + bw, y + bh)]
            lead.paste(tuple(int(v) for v in rgb(ground)), box)
            logo = Image.open(src).convert("RGBA")
            logo = logo.crop(logo.getbbox())
            logo.thumbnail((box[2] - box[0], box[3] - box[1]))
            lead.paste(logo, (box[0], box[1] + (box[3] - box[1]
                                                - logo.height) // 2), logo)
        lead.save(out / f"{name}.png")


def lead_marks(cdir, cfg):
    """`lead_marks:` of charter.yml: [{image, box}], image relative to
    the charter folder, box [x, y, w, h] in pt."""
    return [(cdir / m["image"], m["box"]) for m in cfg.get("lead_marks", [])]


def pptx2pdf(src, dst):
    subprocess.run([HERE / "pptx2pdf.sh", src, dst], check=True)


def render_backgrounds(p, layouts, cfg, out):
    """One slide per role with every placeholder removed: PowerPoint
    draws only the master decoration."""
    out.mkdir(parents=True, exist_ok=True)
    for role in ROLES:
        s = p.slides.add_slide(layouts[cfg["layouts"][role]])
        for ph in list(s.placeholders):
            ph._element.getparent().remove(ph._element)
    p.save(out / "backgrounds.pptx")
    pptx2pdf(out / "backgrounds.pptx", out / "backgrounds.pdf")
    for i, role in enumerate(ROLES, 1):
        subprocess.run(
            [
                "pdfseparate",
                "-f",
                str(i),
                "-l",
                str(i),
                out / "backgrounds.pdf",
                out / f"{role}.pdf",
            ],
            check=True,
        )
        subprocess.run(
            [
                "pdftoppm",
                "-png",
                "-singlefile",
                "-scale-to-x",
                "1920",
                "-scale-to-y",
                "1080",
                out / f"{role}.pdf",
                out / role,
            ],
            check=True,
        )
    (out / "backgrounds.pptx").unlink()
    (out / "backgrounds.pdf").unlink()


def render_layout_sheet(cdir, cfg, brand, out):
    """Every template layout, labelled with its name, as one contact
    sheet: layout names lie, pictures do not."""
    p, layouts = open_template(cdir, cfg, brand)
    for name, lay in layouts.items():
        s = p.slides.add_slide(lay)
        for ph in s.placeholders:
            if ph.has_text_frame:
                ph.text_frame.text = (
                    name
                    if ph.placeholder_format.type
                    in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
                    else ""
                )
    p.save(out / "layouts.pptx")
    pptx2pdf(out / "layouts.pptx", out / "layouts.pdf")
    (out / "layouts.pptx").unlink()


def font_stack(brand, key, fallbacks):
    ty = brand.get("typography", {})
    fam = (
        ty[key]
        if isinstance(ty.get(key), str)
        else ty.get(key, {}).get("family")
    )
    return list(dict.fromkeys([fam, *fallbacks.get(key, [])]))


def colors(brand):
    c = brand["color"]
    pal = c.get("palette", {})

    def resolve(v):
        return pal.get(v, v).lstrip("#").upper()

    named = {k: resolve(v) for k, v in pal.items()}
    for k in ("foreground", "background", "primary", "secondary"):
        if k in c:
            named[k] = resolve(c[k])
    return named


def camel(k):
    return "".join(w.capitalize() for w in re.split(r"[-_]", k))


def write_beamer(cfg, brand, geo, out):
    """Beamer theme: backgrounds from PowerPoint, boxes from the
    template geometry, sizes scaled to the beamer page."""
    W, H = geo["slide"]["w"], geo["slide"]["h"]
    k = (
        160 / 25.4 * 72 / W
    )  # template pt -> beamer pt on the 160 mm wide 16:9 page
    col = colors(brand)
    head, base = (
        font_stack(brand, "headings", cfg.get("font_fallbacks", {})),
        font_stack(brand, "base", cfg.get("font_fallbacks", {})),
    )

    def pick(fams, cs):
        return "".join(
            f"\\IfFontExistsTF{{{f}}}{{{cs}{{{f}}}}}{{" for f in fams
        ) + "}" * len(fams)

    def frac(v, tot):
        return round(v / tot, 4)

    c, s, t = geo["content"], geo["section"], geo["title"]
    lg = logo_box(geo)
    url = brand.get("meta", {}).get("link", "").split("//")[-1]
    # `_brand.yml` headings weight: 600 and up take the face's bold
    # series in LaTeX
    heads = brand.get("typography", {}).get("headings", {})
    bold = (
        "\\bfseries"
        if isinstance(heads, dict) and int(heads.get("weight", 400)) >= 600
        else ""
    )
    align = {"l": "left", "ctr": "center", "r": "right"}
    L = [
        (
            f"% Generated by charter-slides charter.py from the {cfg['name']}"
            " template. Edit the charter, then rebuild."
        ),
        "\\ProvidesPackage{beamerthemecharter}",
        "\\RequirePackage{tikz}\\RequirePackage{iftex}",
        *[
            f"\\definecolor{{brand{camel(n)}}}{{HTML}}{{{v}}}"
            for n, v in col.items()
        ],
        "\\ifLuaTeX\\RequirePackage{fontspec}",
        "  " + pick(base, "\\setsansfont"),
        "  " + pick(head, "\\newfontfamily\\brandheadface"),
        "\\fi",
        "\\providecommand\\brandheadface{\\sffamily}",
        f"\\newcommand\\brandhead{{\\brandheadface{bold}}}",
        "\\renewcommand{\\familydefault}{\\sfdefault}",
        "\\providecommand\\brandfooter{\\insertshortauthor}",
        "\\setbeamertemplate{navigation symbols}{}",
        "\\setbeamercolor{normal text}{fg=brandForeground}",
        "\\setbeamercolor{structure}{fg=brandPrimary}",
        "\\setbeamercolor{frametitle}{fg=brandPrimary}",
        "\\setbeamercolor{title}{fg=brandPrimary}",
        "\\setbeamertemplate{itemize items}{\\textbullet}",
        # figure captions carry credits: small, right-aligned, no
        # "Figure n:" label
        # Quarto loads the caption package, which overrides beamer's
        # caption template
        "\\setbeamertemplate{caption}{\\raggedleft\\tiny\\insertcaption\\par}",
        (
            "\\AtBeginDocument{\\@ifpackageloaded{caption}{"
            "\\captionsetup{labelformat=empty,font=tiny,"
            "justification=raggedleft,singlelinecheck=false}}{}}"
        ),
        (
            "\\setbeamerfont{frametitle}{family=\\brandhead,size="
            f"\\fontsize{{{geo['title_size'] * k:.1f}}}"
            f"{{{geo['title_size'] * k * 0.9:.1f}}}}}"
        ),
        (
            "\\renewcommand\\normalsize{"
            f"\\fontsize{{{geo['body_size'] * k:.1f}}}"
            f"{{{geo['body_size'] * k * 1.2:.1f}}}\\selectfont}}"
        ),
        (
            "\\setbeamerfont{itemize/enumerate body}{size=\\normalsize}"
            "\\setbeamerfont{itemize/enumerate subbody}{size=\\small}"
        ),
        # pandoc writes tables as longtable; body size makes any
        # 4-column table overflow
        (
            "\\RequirePackage{etoolbox}\\AtBeginEnvironment{longtable}{"
            "\\footnotesize}"
        ),
        (
            f"\\setbeamersize{{text margin left={c['body']['x'] * k:.1f}pt,"
            "text margin "
            f"right={(W - c['body']['x'] - c['body']['w']) * k:.1f}pt}}"
        ),
        # frame title in the template's title box, bottom-anchored like
        # the template
        (
            "\\setbeamertemplate{frametitle}{\\vbox to"
            f" {(c['title']['y'] + c['title']['h']) * k:.1f}pt{{\\vfill"
            "\\insertframetitle\\par\\vspace{2pt}}}"
        ),
        (
            "\\newcommand\\brandbg[1]{\\begin{tikzpicture}[remember picture,"
            "overlay]\\node[anchor=north west,inner sep=0] at (current "
            "page.north west) {\\includegraphics[width=\\paperwidth,height="
            "\\paperheight]{#1}};\\end{tikzpicture}}"
        ),
        (
            "\\newcommand\\brandistitle{\\ifnum\\value{framenumber}=1 \\ifx"
            "\\inserttitle\\empty\\else T\\fi\\fi}"
        ),
        "\\providecommand\\brandtitlebg{\\brandbgdir/title.pdf}",
        # `.lead` frames: charter.lua puts \\brandlead in the frame
        # title, typeset before the page ships out
        (
            "\\gdef\\brandislead{F}\\newcommand\\brandlead[1]{\\gdef"
            "\\brandislead{T}\\gdef\\brandleadfile{#1}}"
        ),
        (
            "\\setbeamertemplate{background}{\\if T\\brandistitle\\brandbg{"
            "\\brandtitlebg}\\else\\if T\\brandislead\\brandbg{\\brandbgdir/"
            "\\brandleadfile}\\else\\brandbg{\\brandbgdir/content.pdf}\\fi"
            "\\fi\\gdef\\brandislead{F}}"
        ),
        (
            "\\newcommand\\brandfootbox[5]{\\node[anchor=north west,inner "
            "sep=0,text width=#3,align=#4,font=\\tiny,text=#5] at (#1,#2)}"
        ),
        (
            "\\setbeamertemplate{footline}{\\if T\\brandistitle\\else"
            "\\begin{tikzpicture}[remember picture,overlay,x=\\paperwidth,"
            "y=-\\paperheight,shift={(current page.north west)}]"
        ),
        *[
            f"  \\brandfootbox{{{frac(c[pos]['x'], W)}}}"
            f"{{{frac(c[pos]['y'], H)}}}{{{c[pos]['w'] * k:.1f}pt}}"
            f"{{{align.get(c[pos]['align'], 'left')}}}"
            f"{{brandFoot{pos}}}{{{text}}};"
            for pos, text in (
                ("left", f"\\textbf{{{url}}}"),
                ("center", "\\brandfooter"),
                ("right", "\\insertframenumber"),
            )
            if pos in c
        ],
        "\\end{tikzpicture}\\fi}",
        # title page: template title slide, text placed in its title and
        # subtitle boxes
        # link strip (links.lua): anchored above the footer, whatever
        # the height of the slide content
        (
            "\\newcommand\\brandlinks[1]{\\begin{tikzpicture}[remember "
            "picture,overlay,x=\\paperwidth,y=-\\paperheight,"
            "shift={(current page.north west)}]\\node[anchor=south west,"
            f"inner sep=0pt,text width={frac(c['body']['w'], W)}\\paperwidth,"
            "align=left,font=\\tiny] at "
            f"({frac(c['body']['x'], W)},{frac(strip_bottom(geo), H)}) {{#1}}"
            ";\\end{tikzpicture}}"
        ),
        # project logo (charter.lua, `logo=` on a slide heading): left
        # in the frame title, the title text moved right
        (
            "\\newcommand\\brandlogo[2][]{\\begin{tikzpicture}[remember "
            "picture,overlay,x=\\paperwidth,y=-\\paperheight,"
            "shift={(current page.north west)}]\\node[anchor=west,inner "
            "sep=0pt,#1] at "
            f"({frac(lg['x'], W)},{frac(lg['y'] + lg['h'] / 2, H)}) {{"
            f"\\includegraphics[width={lg['w'] * k:.1f}pt,"
            f"height={lg['h'] * k:.1f}pt,keepaspectratio]{{#2}}}};"
            f"\\end{{tikzpicture}}\\hspace*{{{logo_shift(geo) * k:.1f}pt}}}}"
        ),
        (
            "\\setbeamertemplate{title page}{\\begin{tikzpicture}[remember "
            "picture,overlay,x=\\paperwidth,y=-\\paperheight,shift={(current "
            "page.north west)}]"
        ),
        (
            "  \\node[anchor=south west,inner sep=0,text "
            f"width={t['title']['w'] * k:.1f}pt,font=\\brandhead"
            f"\\fontsize{{{t['title'].get('size', 54) * k:.1f}}}"
            f"{{{t['title'].get('size', 54) * k:.1f}}}\\selectfont,"
            "text=brandTitle] (brandtitle) at "
            f"({frac(t['title']['x'], W)},"
            f"{frac(t['title']['y'] + t['title']['h'], H)}) {{\\hyphenpenalty="
            "10000 \\inserttitle\\par};"
        ),
        (
            "  \\ifdefined\\brandeyebrow\\node[anchor=south west,inner sep=0,"
            "font=\\scriptsize\\bfseries,text=brandEyebrow] at "
            "([yshift=6pt]brandtitle.north west) {\\MakeUppercase{"
            "\\brandeyebrow}};\\fi"
        ),
        (
            "  \\node[anchor=north west,inner sep=0,text "
            f"width={t['body']['w'] * k:.1f}pt,font="
            f"\\fontsize{{{t['body'].get('size', 24) * k:.1f}}}"
            f"{{{t['body'].get('size', 24) * k * 1.2:.1f}}}\\selectfont,"
            "text=brandSubtitle,align=left] at "
            f"({frac(t['body']['x'], W)},{frac(t['body']['y'], H)}) {{"
            "\\insertsubtitle\\\\[2pt]\\insertauthor\\\\\\insertinstitute};"
        ),
        "\\end{tikzpicture}}",
        # section divider: template section layout
        (
            "\\AtBeginSection{{\\setbeamertemplate{background}{\\brandbg{"
            "\\brandbgdir/section.pdf}}\\begin{frame}\\begin{tikzpicture}"
            "[remember picture,overlay,x=\\paperwidth,y=-\\paperheight,"
            "shift={(current page.north west)}]"
        ),
        (
            "  \\node[anchor=south west,inner sep=0,text "
            f"width={s['title']['w'] * k:.1f}pt,font=\\brandhead"
            f"\\fontsize{{{s['title'].get('size', 60) * k:.1f}}}"
            f"{{{s['title'].get('size', 60) * k:.1f}}}\\selectfont,"
            "text=brandSection] at "
            f"({frac(s['title']['x'], W)},"
            f"{frac(s['title']['y'] + s['title']['h'], H)}) {{\\hyphenpenalty="
            "10000 \\insertsection\\par};"
        ),
        "\\end{tikzpicture}\\end{frame}}}",
    ]
    # title-slide label: `eyebrow:` in charter.yml (palette name)
    L.insert(
        3,
        "\\definecolor{brandEyebrow}{HTML}"
        f"{{{col[cfg.get('eyebrow', 'secondary')]}}}",
    )
    L.insert(
        3,
        (
            "\\definecolor{brandTitle}{HTML}"
            f"{{{t['title'].get('color') or col['foreground']}}}"
        ),
    )
    L.insert(
        3,
        (
            "\\definecolor{brandSubtitle}{HTML}"
            f"{{{t['body'].get('color') or col['background']}}}"
        ),
    )
    for pos in ("left", "center", "right"):
        if pos in c:
            L.insert(
                3,
                (
                    f"\\definecolor{{brandFoot{pos}}}{{HTML}}"
                    f"{{{c[pos].get('color') or col['secondary']}}}"
                ),
            )
    L.insert(
        3,
        (
            "\\definecolor{brandSection}{HTML}"
            f"{{{s['title'].get('color') or col['primary']}}}"
        ),
    )
    (out / "beamerthemecharter.sty").write_text("\n".join(L) + "\n")


def strip_bottom(geo):
    """Bottom edge of the link strip, in pt: just above the footer."""
    c = geo["content"]
    return (
        min(
            (c[k]["y"] for k in FOOTER_TYPES.values() if k in c),
            default=geo["slide"]["h"],
        )
        - 8
    )


def logo_box(geo):
    """Box of a slide's `logo=` image, in pt: left in the title box, on
    the lower half where the text sits. The title moves right by
    `logo_shift`; the template mark stays where it is."""
    t = geo["content"]["title"]
    h = 0.45 * t["h"]
    return {
        "x": t["x"] + 7.2,
        "y": t["y"] + t["h"] - h - 0.08 * t["h"],
        "w": 3 * h,
        "h": h,
    }


def logo_shift(geo):
    """How far the title text moves right on a slide with a project
    logo, in pt."""
    lg = logo_box(geo)
    return lg["w"] + 12


def write_scss(cfg, brand, geo, out):
    """revealjs theme: brand colours and fonts, template boxes as
    percentages of the slide."""
    W, H = geo["slide"]["w"], geo["slide"]["h"]

    def px(v):  # decks render at 1600x900
        return f"{v * 1600 / W:.0f}px"

    def pc(v, tot):
        return f"{100 * v / tot:.2f}%"

    col = colors(brand)

    def stack(key):
        return (
            ", ".join(
                f'"{f}"'
                for f in font_stack(brand, key, cfg.get("font_fallbacks", {}))
            )
            + ", sans-serif"
        )

    c, s, t = geo["content"], geo["section"], geo["title"]
    lg = logo_box(geo)
    # PowerPoint insets text 7.2 pt left and right, 3.6 pt top and
    # bottom inside a placeholder
    inset = f"padding: {px(3.6)} {px(7.2)}; box-sizing: border-box;"

    def box(b):
        return (
            f"position: absolute; left: {pc(b['x'], W)}; top: "
            f"{pc(b['y'], H)}; width: {pc(b['w'], W)}; height: "
            f"{pc(b['h'], H)}; margin: 0; {inset}"
        )

    def foot(pos, cls, extra=""):
        return (
            f".reveal .brand-foot .{cls} {{ left: {px(c[pos]['x'])}; top:"
            f" {px(c[pos]['y'])}; width: {px(c[pos]['w'])}; height:"
            f" {px(c[pos]['h'])}; {extra} }}"
            if pos in c
            else f".reveal .brand-foot .{cls} {{ display: none; }}"
        )

    ref = c.get("center") or c.get("right") or {}

    # footer text keeps the template placeholder's alignment and colour
    def fjust(pos):
        return (
            f"justify-content: {JUSTIFY[c[pos]['align']]}; color: "
            f"#{c[pos].get('color') or col['secondary']};"
            if pos in c
            else ""
        )

    # Google faces from _brand.yml load in the browser; LaTeX and
    # PowerPoint use their own fallbacks
    google = [
        f
        for f in brand.get("typography", {}).get("fonts", [])
        if f.get("source") == "google"
    ]
    fonts = "&".join(
        f"family={f['family'].replace(' ', '+')}"
        + (
            f":wght@{';'.join(map(str, sorted(f['weight'])))}"
            if f.get("weight")
            else ""
        )
        for f in google
    )
    font_import = (
        f"@import url('https://fonts.googleapis.com/css2?"
        f"{fonts}&display=swap');"
        if google
        else ""
    )
    # title-slide label: `eyebrow:` in charter.yml (palette name)
    eyebrow = (
        f".reveal .slides .eyebrow {{ color: #{col[cfg['eyebrow']]}; }}\n"
        if cfg.get("eyebrow")
        else ""
    )
    css = f"""/*-- scss:defaults --*/
// Generated by charter-slides charter.py from the {cfg["name"]} template. \
Edit the charter, then rebuild.
{font_import}
{chr(10).join(f"$brand-{n}: #{v};" for n, v in col.items())}
$body-bg: #{col["background"]};
$body-color: #{col["foreground"]};
$link-color: #{col["primary"]};
$presentation-heading-color: #{col["primary"]};
$font-family-sans-serif: {stack("base")};
$presentation-heading-font: {stack("headings")};
$presentation-heading-font-weight: normal;
// PowerPoint shrinks body text to fit its box, revealjs does not
$presentation-font-size-root: {px(geo["body_size"] * 0.8)};

/*-- scss:rules --*/
{eyebrow}.reveal .slides section.slide.level2 > h2 {{ {box(c["title"])} \
display: flex; align-items: flex-end; font-size: {px(geo["title_size"])}; \
line-height: 0.9; }}
.reveal .slides section.slide.level2 {{ \
padding-top: {px(c["body"]["y"])} !important; \
padding-left: {px(c["body"]["x"])}; \
padding-right: {px(W - c["body"]["x"] - c["body"]["w"])}; \
box-sizing: border-box; height: 100%; }}
.reveal .slides section.title-slide.level1 > h1 {{ \
{box(s["title"])} display: flex; align-items: flex-end; \
font-size: {px(s["title"].get("size", 60))}; \
color: #{s["title"].get("color") or col["primary"]}; }}
#title-slide .title {{ {box(t["title"])} display: flex; \
flex-direction: column; justify-content: flex-end; align-items: flex-start; \
font-size: {px(t["title"].get("size", 54))}; \
color: #{t["title"].get("color") or col["foreground"]}; text-align: left; }}
// subtitle, authors and institute flow down from the body box top, so a \
wrapped subtitle pushes the rest down
// Quarto marks the title slide `center`: reveal then shifts it down and \
shrinks it; pin it to the template box
#title-slide {{ top: 0 !important; height: 100% !important; \
box-sizing: border-box; padding: {px(t["body"]["y"] + 3.6)} \
{px(W - t["body"]["x"] - t["body"]["w"] + 7.2)} 0 {px(t["body"]["x"] + 7.2)} \
!important; text-align: left; }}
#title-slide .subtitle, #title-slide .quarto-title-authors {{ \
position: static; margin: 0; color: \
#{t["body"].get("color") or col["background"]}; text-align: left; \
font-size: {px(t["body"].get("size", 24))}; }}
#title-slide .quarto-title-authors {{ display: block; margin-top: 0.6em; \
font-size: {px(t["body"].get("size", 24) * 0.7)}; line-height: 1.5; }}
#title-slide .quarto-title-author {{ padding: 0; }}
#title-slide .quarto-title-author-name, #title-slide \
.quarto-title-affiliation {{ margin: 0; }}
.reveal table {{ font-size: 0.65em; }}
// footer drawn inside each slide (charter.lua), so it scales with the slide \
instead of sticking to the window edges
.reveal .footer, .reveal .slide-number {{ display: none !important; }}
.reveal .slides section.slide {{ height: 100%; box-sizing: border-box; }}
.reveal .brand-foot > span {{ position: absolute; display: flex; \
align-items: center; color: #{ref.get("color") or col["secondary"]}; \
font-size: {px(ref.get("size", 12))}; line-height: 1; }}
{foot("left", "brand-url", fjust("left") + " font-weight: bold;")}
.reveal .brand-foot .brand-url::after {{ \
content: "{brand.get("meta", {}).get("link", "").split("//")[-1]}"; }}
{foot("center", "brand-text", fjust("center"))}
{foot("right", "brand-num", fjust("right"))}
.reveal .links {{ left: {px(c["body"]["x"])}; \
right: {px(W - c["body"]["x"] - c["body"]["w"])}; \
bottom: {px(H - strip_bottom(geo))}; }}
.reveal .brand-logo {{ position: absolute; left: {px(lg["x"])}; \
top: {px(lg["y"])}; width: {px(lg["w"])}; height: {px(lg["h"])}; margin: 0; }}
.reveal .brand-logo img {{ width: 100%; height: 100%; margin: 0; \
object-fit: contain; object-position: left center; }}
.reveal .slides section.slide:has(> .brand-logo) > h2 {{ \
padding-left: {px(7.2 + logo_shift(geo))}; }}
"""
    (out / f"{cfg['name']}.scss").write_text(css)


def write_icons(brand, ext):
    """Link strip icons: SVG for revealjs (currentColor), PNG in the
    charter colour for pptx and beamer."""
    from diagram import svg_render  # here: diagram.py imports this module

    shutil.copytree(HERE / "icons", ext / "icons")
    for svg in (ext / "icons").glob("*.svg"):
        svg_render(
            svg.read_text()
            .replace("currentColor", f"#{colors(brand)['secondary']}")
            .encode(),
            svg.with_suffix(".png"),
            96,
        )


def write_extension(cfg, ext):
    """Quarto format extension: `format: <name>-pptx | <name>-beamer |
    <name>-revealjs` in a deck."""
    shutil.copy(HERE / "charter.lua", ext / "charter.lua")
    shutil.copy(HERE / "links.lua", ext / "links.lua")
    shutil.copy(HERE / "components.scss", ext / "components.scss")
    shutil.copytree(HERE / "vendor" / "pointer", ext / "pointer")
    spec = {
        "title": f"{cfg['name']} charter",
        "author": "charter-slides charter.py (generated, do not edit)",
        "quarto-required": ">=1.6.0",
        "contributes": {
            "formats": {
                "common": {"filters": ["links.lua", "charter.lua"]},
                # deck-local reference doc: the pre-render step writes
                # it with the deck footer filled
                "pptx": {"reference-doc": "_reference.pptx"},
                # no embed-resources: Quarto refuses chalkboard in
                # self-contained output (slides.html + slides_files/)
                "revealjs": {
                    "theme": [
                        "default",
                        f"{cfg['name']}.scss",
                        "components.scss",
                    ],
                    "width": 1600,
                    "height": 900,
                    "transition": "fade",
                    "transition-speed": "fast",
                    "background-transition": "fade",
                    # margin 0: the slide fills the same letterboxed box
                    # as the `contain` background; slide-number "c"
                    # (hidden by the charter CSS) makes "g" + number
                    # jump to the flat slide number, the one in the
                    # footer, across the vertical stacks of the parts
                    "slide-number": "c",
                    "center": False,
                    "controls": False,
                    "margin": 0,
                    "chalkboard": {"theme": "whiteboard"},
                    "revealjs-plugins": ["pointer"],
                },
                "beamer": {
                    "aspectratio": 169,
                    "pdf-engine": "lualatex",
                    "classoption": ["t"],
                },
            }
        },
    }
    (ext / "_extension.yml").write_text(
        yaml.safe_dump(spec, sort_keys=False, allow_unicode=True)
    )


def build(cdir):
    cfg, brand = load(cdir)
    out = cdir / "build"
    if out.exists():
        shutil.rmtree(out)
    ext = out / "_extensions" / cfg["name"]
    ext.mkdir(parents=True)
    p, layouts = open_template(cdir, cfg, brand)
    missing = [n for n in PANDOC_LAYOUTS if n not in layouts]
    if missing:
        sys.exit(
            "pandoc needs these layout names, alias them in charter.yml:"
            f" {missing}"
        )
    geo = geometry(p, layouts, cfg)
    bundle = ext / "charter"
    bundle.mkdir()
    save_reference(p, bundle / "reference-base.pptx")
    render_backgrounds(p, layouts, cfg, ext / "backgrounds")
    write_mark(layouts, cfg, ext / "backgrounds")
    write_lead(brand, ext / "backgrounds", lead_marks(cdir, cfg))
    render_layout_sheet(cdir, cfg, brand, out)
    write_beamer(cfg, brand, geo, ext)
    write_scss(cfg, brand, geo, ext)
    write_extension(cfg, ext)
    write_icons(brand, ext)
    (bundle / "geometry.yml").write_text(yaml.safe_dump(geo, sort_keys=False))
    for f in ("charter.yml", "_brand.yml"):
        shutil.copy(cdir / f, bundle / f)
    (ext / "tools").mkdir()
    for f in RENDER_TOOLS:
        shutil.copy(HERE / f, ext / "tools" / f)
    print(f"charter {cfg['name']} built in {out}")


def front_matter(qmd):
    m = re.match(r"^---\n(.*?)\n---\n", qmd.read_text(), re.S)
    return yaml.safe_load(m.group(1)) if m else {}


def reference(qmd):
    # Quarto splits pre-render commands on whitespace without a shell:
    # paths go through _quarto.yml, not argv
    *_, ext = deck_charter(qmd.parent)
    fm = front_matter(qmd)
    footer = fm.get("footer") or sys.exit(
        f"{qmd}: set `footer:` in the front matter, it fills the pptx, beamer"
        " and revealjs footers"
    )
    p = Presentation(ext / "charter" / "reference-base.pptx")
    for m in p.slide_masters:
        # pandoc copies the slide number only when the master shows it;
        # templates often ship with it off (GANIL: sldNum="0")
        hf = m._element.find(qn("p:hf"))
        if hf is not None:
            hf.attrib.pop("sldNum", None)
        for el in [m, *m.slide_layouts]:
            for ph in el.placeholders:
                if ph.placeholder_format.type == PP_PLACEHOLDER.FOOTER:
                    # an empty footer box has no run: its style sits in
                    # the list style
                    runs = [
                        r
                        for para in ph.text_frame.paragraphs
                        for r in para.runs
                    ] or [ph.text_frame.paragraphs[0].add_run()]
                    runs[0].text = footer
                    for r in runs[1:]:
                        r.text = ""
    p.save(qmd.parent / "_reference.pptx")


def hook(proj, key, cmd, mark):
    """Add cmd to a Quarto pre/post-render hook, keeping the deck's own
    entries; an older form of cmd (same mark) is replaced."""
    cur = proj.get(key) or []
    cur = [cur] if isinstance(cur, str) else list(cur)
    at = next((i for i, c in enumerate(cur) if mark in c), None)
    if at is None:
        cur.append(cmd)
    else:  # in place: the order of post-render steps matters
        cur = cur[:at] + [cmd] + [c for c in cur[at + 1 :] if mark not in c]
    proj[key] = cur if len(cur) > 1 else cmd


def deck(cdir, ddir):
    cfg, _ = load(cdir)
    src = cdir / "build" / "_extensions" / cfg["name"]
    if not src.exists():
        sys.exit(f"{src} missing: run `charter.py build {cdir}` first")
    dst = ddir / "_extensions" / cfg["name"]
    if dst.exists():
        shutil.rmtree(dst)
    shutil.copytree(src, dst)
    if not (ddir / "slides.qmd").exists():
        shutil.copytree(HERE / "starter", ddir, dirs_exist_ok=True)
        qmd = ddir / "slides.qmd"
        qmd.write_text(qmd.read_text().replace("CHARTER-", f"{cfg['name']}-"))
    q = ddir / "_quarto.yml"
    conf = (yaml.safe_load(q.read_text()) or {}) if q.exists() else {}
    proj = conf.setdefault("project", {})
    proj.setdefault("output-dir", "build")
    # revealjs backgrounds referenced by relative path: copy them into
    # build/ so it stays self-sufficient
    proj.setdefault(
        "resources", [f"_extensions/{cfg['name']}/backgrounds/*.png"]
    )
    # relative paths: Quarto runs hooks from the deck folder and splits
    # them on whitespace, without a shell
    tools = f"_extensions/{cfg['name']}/tools"
    hook(
        proj,
        "pre-render",
        f"uv run {tools}/charter.py reference",
        "charter.py reference",
    )
    hook(proj, "pre-render", f"uv run {tools}/diagram.py", "diagram.py")
    hook(proj, "pre-render", f"uv run {tools}/talks.py", "talks.py")
    # pptx: tiles, cards and steps redrawn as shapes after pandoc
    # (pptx_components.py)
    hook(
        proj,
        "post-render",
        f"uv run {tools}/pptx_components.py",
        "pptx_components.py",
    )
    hook(proj, "post-render", f"uv run {tools}/pptx_links.py", "pptx_links.py")
    conf["charter"] = f"_extensions/{cfg['name']}"
    q.write_text(yaml.safe_dump(conf, sort_keys=False))
    # `quarto render --profile single --to <P>-revealjs`: one HTML file
    # with everything inside, for a page that shows the deck in a frame.
    # Quarto refuses the chalkboard in it; math stays as text, with no
    # script fetched from a CDN.
    single = {"embed-resources": True, "chalkboard": False,
              "html-math-method": "plain"}
    (ddir / "_quarto-single.yml").write_text(yaml.safe_dump({
        "format": {f"{cfg['name']}-revealjs": single}}, sort_keys=False))
    # `--profile embed`: the same file for a host page with its own
    # frame: no title slide, charter backgrounds or footer, transparent
    # ground, `{.noembed}` slides left out (charter.lua).
    (ddir / "_quarto-embed.yml").write_text(yaml.safe_dump({
        "format": {f"{cfg['name']}-revealjs": single | {
            "charter-embed": True}}}, sort_keys=False))
    print(
        f"{cfg['name']} extension installed in {dst}; formats: "
        f"{cfg['name']}-pptx, {cfg['name']}-beamer, {cfg['name']}-revealjs"
    )


if __name__ == "__main__":
    ap = argparse.ArgumentParser(
        description=__doc__,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("build").add_argument("charter", type=pathlib.Path)
    d = sub.add_parser("deck")
    d.add_argument("charter", type=pathlib.Path)
    d.add_argument("deck", type=pathlib.Path)
    sub.add_parser("lead").add_argument("charter", type=pathlib.Path)
    r = sub.add_parser("reference")
    r.add_argument(
        "qmd", type=pathlib.Path, nargs="?", default=pathlib.Path("slides.qmd")
    )
    a = ap.parse_args()
    if a.cmd == "build":
        build(a.charter.resolve())
    elif a.cmd == "deck":
        deck(a.charter.resolve(), a.deck.resolve())
    elif a.cmd == "lead":
        cdir = a.charter.resolve()
        cfg, brand = load(cdir)
        write_lead(
            brand,
            cdir / "build" / "_extensions" / cfg["name"] / "backgrounds",
            lead_marks(cdir, cfg),
        )
    else:
        reference(a.qmd.resolve())
