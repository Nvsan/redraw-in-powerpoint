"""Render a Codex-authored scene in PowerPoint. The portable backend is opt-in."""
import argparse
import csv
import json
import math
import os
from pathlib import Path
import re
import xml.etree.ElementTree as ET
from zipfile import ZipFile

TYPES = {"rect": 1, "roundRect": 5, "ellipse": 9, "triangle": 7, "diamond": 4,
         "hexagon": 10, "arrow": 33, "cylinder": 13, "parallelogram": 2}
FIELDS = set("name kind box points closed text size font bold align color fill stroke weight opacity rotation head".split())


def check(ok, msg):
    if not ok:
        raise ValueError(msg)


def numbers(v):
    return isinstance(v, list) and all(type(n) in (int, float) and math.isfinite(n) for n in v)


def validate(d):
    check(set(d) <= {"canvas", "background", "objects"}, "Unexpected scene key")
    wh = d["canvas"]
    check(numbers(wh) and len(wh) == 2 and min(wh) > 0, "Invalid canvas")
    check(max(wh)/min(wh) <= 56, "Split extreme aspect ratios into panels")
    color = lambda c: isinstance(c, str) and re.fullmatch("#[0-9a-fA-F]{6}", c)
    check(color(d.get("background", "#FFFFFF")), "Invalid background")
    names = set()
    check(isinstance(d["objects"], list) and d["objects"], "No objects")
    for o in d["objects"]:
        n, k = o["name"], o["kind"]
        check(isinstance(n, str) and n.strip() and n.casefold() not in names and
              not re.search(r"[\x00-\x1f]", n), f"Bad or duplicate name: {n!r}")
        names.add(n.casefold())
        check(set(o) <= FIELDS and k in {*TYPES, "text", "line", "path"}, n+" invalid field or kind")
        if k in ("line", "path"):
            p = o["points"]
            check(len(p) >= 2 and all(numbers(a) and len(a) in (2, 6) for a in p)
                  and len(p[0]) == 2 and (k == "path" or (len(p) == len(p[1]) == 2))
                  and "box" not in o, n+" invalid points")
            check(k != "line" or p[0] != p[1], n+" zero-length line")
        else:
            b = o["box"]
            check(numbers(b) and len(b) == 4 and min(b[2:]) > 0 and "points" not in o, n+" invalid box")
        for f in ("color", "fill", "stroke"):
            if f in o:
                check(color(o[f]), n+" invalid "+f)
        check(numbers([o.get(f, 1) for f in ("size", "rotation", "opacity", "weight")]) and
              0 <= o.get("opacity", 1) <= 1 and o.get("weight", 1) > 0, n+" invalid styling")
        check(all(type(o[f]) is bool for f in ("head", "closed", "bold") if f in o), n+" invalid flag")
        check("closed" not in o or k == "path", n+" closed applies to paths")
        check("head" not in o or k in ("line", "path"), n+" head applies to lines or paths")
        if k == "text":
            check(isinstance(o["text"], str) and o["text"].strip() and o["size"] > 0
                  and o.get("align", "center") in ("left", "center", "right"), n+" invalid text")
        else:
            check(not ({"text", "font", "size", "bold", "align", "color"} & set(o)), n+" use a separate text object")
            check("stroke" in o or ("fill" in o and o.get("opacity", 1) > 0), n+" invisible")
        if k == "line" or (k == "path" and not o.get("closed")):
            check("stroke" in o and "fill" not in o, n+" open path needs a stroke only")


def transform(o, scale, dx=0, dy=0):
    def xy(a):
        return [v*scale + (dx if i%2 == 0 else dy) for i, v in enumerate(a)]
    r = dict(o)
    if "box" in o:
        b = o["box"]
        r["box"] = xy(b[:2]) + [v*scale for v in b[2:]]
    else:
        r["points"] = [xy(a) for a in o["points"]]
    r["weight"] = max(0.1, o.get("weight", 1)*scale)
    if "size" in o:
        r["size"] = max(1, o["size"]*scale)
    return r


def pages(d, parts):
    w, h = d["canvas"]
    s = max(960/max(w, h), 72/min(w, h))
    w, h = round(w*s, 3), round(h*s, 3)
    objs = [transform(o, s) for o in d["objects"]]
    slides = [(d.get("background", "#FFFFFF"), objs)]
    if parts:
        cols = min(6, max(1, round(math.sqrt(12*w/h))))
        rows = max(1, 12//cols)
        cw, ch = w/cols, h/rows
        for i, o in enumerate(objs):
            j = i % (cols*rows)
            if j == 0:
                slides.append(("#A1AAB6", []))
            if "box" in o:
                x, y, a, b = o["box"]
            else:
                p = sum(o["points"], [])
                xx, yy = p[::2], p[1::2]
                x, y = min(xx), min(yy)
                a, b = max(xx)-x, max(yy)-y
            angle = math.radians(o.get("rotation", 0))
            c, t = abs(math.cos(angle)), abs(math.sin(angle))
            pad = o["weight"] * (8 if o.get("head") else 2)
            z = min(2, 0.82*cw/(a*c+b*t+pad), 0.80*ch/(a*t+b*c+pad))
            slides[-1][1].append(transform(o, z, (j%cols+.5)*cw-z*(x+a/2), (j//cols+.5)*ch-z*(y+b/2)))
    return w, h, slides


def rgb(s):
    return int.from_bytes(bytes.fromhex(s[1:]), "little")


def com_draw(shapes, o):
    k = o["kind"]
    if k == "line":
        shape = shapes.AddLine(*sum(o["points"], []))
    elif k == "path":
        pts = o["points"]
        builder = shapes.BuildFreeform(1, *pts[0])
        for seg in pts[1:]:
            if len(seg) == 2:
                builder.AddNodes(0, 0, *seg)
            else:
                builder.AddNodes(1, 1, *seg)
        if o.get("closed") and pts[-1][-2:] != pts[0]:
            builder.AddNodes(0, 0, *pts[0])
        shape = builder.ConvertToShape()
    elif k == "text":
        shape = shapes.AddTextbox(1, *o["box"])
        tf = shape.TextFrame
        tf.AutoSize = 0
        tf.WordWrap = 0
        tf.MarginTop = tf.MarginBottom = tf.MarginLeft = tf.MarginRight = 0
        tf.VerticalAnchor = 3
        tr = tf.TextRange
        tr.Text = o["text"].replace("\n", "\r")
        tr = tf.TextRange
        tr.ParagraphFormat.Alignment = {"left":1, "center":2, "right":3}[o.get("align", "center")]
        tr.Font.Name = o.get("font", "Microsoft YaHei")
        tr.Font.NameFarEast = o.get("font", "Microsoft YaHei")
        tr.Font.Size = o["size"]
        tr.Font.Bold = -1 if o.get("bold") else 0
        tr.Font.Color.RGB = rgb(o.get("color", "#000000"))
    else:
        shape = shapes.AddShape(TYPES[k], *o["box"])
    shape.Name = o["name"]
    shape.Shadow.Visible = 0
    if k != "line":
        shape.Fill.Visible = -1 if "fill" in o else 0
        if "fill" in o:
            shape.Fill.Solid()
            shape.Fill.ForeColor.RGB = rgb(o["fill"])
            shape.Fill.Transparency = 1-o.get("opacity", 1)
    shape.Line.Visible = -1 if "stroke" in o else 0
    if "stroke" in o:
        shape.Line.ForeColor.RGB = rgb(o["stroke"])
        shape.Line.Weight = o["weight"]
        if o.get("head"):
            shape.Line.EndArrowheadStyle = 2
    if o.get("rotation"):
        shape.Rotation = o["rotation"]


def desktop(out, w, h, slides):
    if os.name != "nt":
        raise SystemExit("Desktop mode needs a Windows session with PowerPoint. No fallback was selected.")
    from win32com.client import Dispatch
    app = Dispatch("PowerPoint.Application")
    app.Visible = -1
    pres = app.Presentations.Add(-1)
    try:
        pres.PageSetup.SlideWidth = w
        pres.PageSetup.SlideHeight = h
        for i, (bg, objs) in enumerate(slides, 1):
            slide = pres.Slides.Add(i, 12)
            slide.FollowMasterBackground = 0
            slide.DisplayMasterShapes = 0
            slide.Background.Fill.Solid()
            slide.Background.Fill.ForeColor.RGB = rgb(bg)
            for o in objs:
                com_draw(slide.Shapes, o)
        pres.SaveAs(str(out), 24)
    finally:
        # Only discard the generated, script-owned working presentation.
        pres.Saved = -1
        pres.Close()
    review = app.Presentations.Open(str(out), -1, 0, 0)
    try:
        check(review.Slides.Count == len(slides), "Slide count after reopen")
        for i, (_, objs) in enumerate(slides, 1):
            slide = review.Slides.Item(i)
            check(slide.Shapes.Count == len(objs), f"Object count on page {i}")
            for o in objs:
                shp = slide.Shapes.Item(o["name"])
                if o["kind"] == "text":
                    tr = shp.TextFrame.TextRange
                    if tr.BoundWidth > shp.Width+1 or tr.BoundHeight > shp.Height+1:
                        print(f"Check text bounds on page {i}: {o['name']}")
            slide.Export(str(out.with_suffix(f".{i}.png")), "PNG", round(1920*w/max(w,h)), round(1920*h/max(w,h)))
    finally:
        review.Close()


def portable(out, w, h, slides):
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_CONNECTOR
    from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR, PP_ALIGN
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.util import Pt

    def color(c):
        return RGBColor.from_string(c[1:].upper())

    def tag(parent, name, **attrs):
        e = OxmlElement("a:"+name)
        for a, v in attrs.items():
            e.set(a, str(v))
        parent.append(e)
        return e

    def freeform(o):
        p = o["points"]
        flat = sum(p, [])
        x, y = min(flat[::2]), min(flat[1::2])
        a, b = max(flat[::2])-x, max(flat[1::2])-y
        shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Pt(x), Pt(y), Pt(max(.001,a)), Pt(max(.001,b)))
        sp = shape._element.spPr
        geo = sp.prstGeom
        custom = OxmlElement("a:custGeom")
        sp.replace(geo, custom)
        for name in ["avLst", "gdLst", "ahLst", "cxnLst"]:
            tag(custom, name)
        tag(custom, "rect", l="l", r="r", t="t", b="b")
        path = tag(tag(custom, "pathLst"), "path", w=shape.width, h=shape.height)
        for i, segment in enumerate(p):
            node = tag(path, "moveTo" if not i else ("lnTo" if len(segment)==2 else "cubicBezTo"))
            for u, v in zip(segment[::2], segment[1::2]):
                tag(node, "pt", x=Pt(u-x), y=Pt(v-y))
        if o.get("closed"):
            tag(path, "close")
        return shape

    deck = Presentation()
    deck.slide_width, deck.slide_height = Pt(w), Pt(h)
    for bg, objs in slides:
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = color(bg)
        for o in objs:
            k = o["kind"]
            if k == "line":
                shape = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(Pt, sum(o["points"], [])))
            elif k == "path":
                shape = freeform(o)
            elif k == "text":
                shape = slide.shapes.add_textbox(*map(Pt, o["box"]))
                tf = shape.text_frame
                tf.auto_size, tf.word_wrap, tf.vertical_anchor = MSO_AUTO_SIZE.NONE, False, MSO_ANCHOR.MIDDLE
                tf.margin_top = tf.margin_left = tf.margin_right = tf.margin_bottom = 0
                tf.text = o["text"]
                for para in tf.paragraphs:
                    para.alignment = getattr(PP_ALIGN, o.get("align","center").upper())
                    for run in para.runs:
                        run.font.name = o.get("font", "Microsoft YaHei")
                        run.font.size, run.font.bold = Pt(o["size"]), o.get("bold", False)
                        run.font.color.rgb = color(o.get("color","#000000"))
                        tag(run._r.get_or_add_rPr(), "ea", typeface=run.font.name)
            else:
                shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE(TYPES[k]), *map(Pt, o["box"]))
            shape.name = o["name"]
            shape.shadow.inherit = False
            for ref in shape._element.xpath("./p:style/a:effectRef"):
                ref.set("idx", "0")
            if k != "line":
                if "fill" in o:
                    shape.fill.solid()
                    shape.fill.fore_color.rgb = color(o["fill"])
                    if "opacity" in o:
                        tag(shape._element.spPr.xpath("./a:solidFill/a:srgbClr")[0], "alpha", val=round(o["opacity"]*100000))
                else:
                    shape.fill.background()
            if "stroke" in o:
                shape.line.color.rgb = color(o["stroke"])
                shape.line.width = Pt(o["weight"])
                if o.get("head"):
                    tag(shape._element.spPr.get_or_add_ln(), "tailEnd", type="triangle")
            else:
                shape.line.fill.background()
            if o.get("rotation"):
                shape.rotation = o["rotation"]
    deck.save(str(out))


def audit(out, slides):
    ns = {"p":"http://schemas.openxmlformats.org/presentationml/2006/main",
          "a":"http://schemas.openxmlformats.org/drawingml/2006/main"}
    with ZipFile(out) as z:
        check(z.testzip() is None, "Damaged file")
        check(len([s for s in z.namelist() if re.fullmatch("ppt/slides/slide[0-9]+.xml",s)]) == len(slides), "Page count")
        for i, (_, objs) in enumerate(slides, 1):
            page = ET.fromstring(z.read(f"ppt/slides/slide{i}.xml"))
            check(page.find(".//a:blip", ns) is None and page.find(".//p:pic", ns) is None, f"Image on slide {i}")
            found = {}
            for item in page.find("p:cSld/p:spTree", ns):
                if item.tag.split("}")[-1] not in ("sp", "cxnSp"):
                    continue
                attrs = item.find(".//p:cNvPr", ns)
                name = attrs.get("name")
                check(name not in found and attrs.get("hidden") not in ("1","true"), f"Duplicate or hidden: {name}")
                found[name] = "".join(t.text or "" for t in item.findall(".//a:t", ns))
            check(set(found) == {o["name"] for o in objs}, f"Name mismatch on slide {i}: {list(found)}")
            for o in objs:
                if o["kind"] == "text":
                    check(found[o["name"]] == "".join(o["text"].splitlines()), "Text mismatch: "+o["name"])
    print(f"Verified {len(slides)} slides, {len(slides[0][1])} named source objects, no picture fills or picture shapes on slides.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("scene", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--portable", action="store_true", help="Generate OOXML offline without controlling PowerPoint")
    parser.add_argument("--no-parts", action="store_true")
    parser.add_argument("--check", action="store_true", help="Only validate the input")
    args = parser.parse_args()
    d = json.loads(args.scene.read_text(encoding="utf-8-sig"))
    validate(d)
    w, h, slides = pages(d, not args.no_parts)
    if args.check:
        print(f"Scene valid: {w} x {h} pt, {len(slides)} slides")
        return
    out = args.output.absolute()
    check(out.suffix.lower() == ".pptx", "Use a .pptx filename")
    index = out.with_suffix(".csv")
    targets = [out, index] + ([] if args.portable else [out.with_suffix(f".{i}.png") for i in range(1,len(slides)+1)])
    for f in targets:
        check(not os.path.lexists(f), "Choose a new output name. File exists: "+str(f))
    out.parent.mkdir(parents=True, exist_ok=True)
    (portable if args.portable else desktop)(out, w, h, slides)
    audit(out, slides)
    part = {o["name"]: i for i, (_, objects) in enumerate(slides[1:], 2) for o in objects}
    with index.open("x", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["原图层序（从底到顶）","选择窗格名称","类型","拆件页码"])
        for i, o in enumerate(d["objects"], 1):
            n = o["name"]
            writer.writerow([i, "'"+n if n.lstrip()[0] in "=+-@" else n, o["kind"], part.get(n, "")])
    print("Offline OOXML" if args.portable else "PowerPoint desktop", out, index)


if __name__ == "__main__":
    main()
