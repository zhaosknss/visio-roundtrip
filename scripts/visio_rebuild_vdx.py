"""Rebuild a single-page VSDX with explicit vector geometry as legacy VDX XML."""

import argparse
from pathlib import Path
from zipfile import ZipFile, BadZipFile
from xml.etree import ElementTree as E
from visio_checks import REL, VREL, RID, VIS, _target

DEFAULT_FONTS = ("Calibri", "Times New Roman", "SimSun", "SimHei")
groups = {
    "XForm": "PinX PinY Width Height LocPinX LocPinY Angle FlipX FlipY ResizeMode",
    "Line": "LineWeight LineColor LinePattern Rounding LineCap",
    "Fill": "FillForegnd FillBkgnd FillPattern ShdwPattern",
    "TextBlock": "LeftMargin RightMargin TopMargin BottomMargin VerticalAlign TextBkgnd TextDirection",
    "TextXForm": "TxtPinX TxtPinY TxtWidth TxtHeight TxtLocPinX TxtLocPinY",
    "Misc": "NoSnap ObjType",
    "Group": "SelectMode IsTextEditTarget",
}


def clean(r):
    for i in r.iter():
        i.tag = i.tag.split("}")[-1]

    return r


def cells(src, dst, fonts, names=None):
    for c in src.findall("Cell"):
        n = c.get("N")
        v = c.get("V")
        if names and n not in names.split():
            continue
        if n in ("Font", "AsianFont"):
            v = str(fonts.index(v))
        if n == "LangID":
            v = {"zh-CN": "2052", "en-US": "1033"}.get(v, v)
            if not v.isdecimal():
                raise ValueError("Use a numeric language ID, zh-CN or en-US")
        t = E.SubElement(dst, n)
        t.text = v
        if c.get("F"):
            t.set("F", c.get("F"))


def shapes(src, dst, fonts):
    box = E.SubElement(dst, "Shapes")
    for s in src.find("Shapes"):
        sh = E.SubElement(box, "Shape", dict(s.attrib))
        for k, v in groups.items():
            a = E.Element(k)
            cells(s, a, fonts, v)
            if len(a):
                sh.append(a)
        for sec in s.findall("Section"):
            k = sec.get("N")
            if k == "Geometry":
                g = E.SubElement(sh, "Geom", IX=sec.get("IX", "0"))
                cells(sec, g, fonts)
                for row in sec.findall("Row"):
                    if not row.get("T") or not row.get("IX"):
                        raise ValueError("Geometry rows need a type and index")
                    cells(row, E.SubElement(g, row.get("T"), IX=row.get("IX")), fonts)
            else:
                if k not in ("Character", "Paragraph"):
                    raise ValueError(f"Unsupported section: {k}")
                for row in sec.findall("Row"):
                    cells(
                        row,
                        E.SubElement(
                            sh,
                            {"Character": "Char", "Paragraph": "Para"}[k],
                            IX=row.get("IX", "0"),
                        ),
                        fonts,
                    )
        if s.find("Text") is not None:
            sh.insert(0, E.fromstring(E.tostring(s.find("Text"))))
        if s.find("Shapes") is not None:
            shapes(s, sh, fonts)


def rebuild(f, target):
    if target.suffix.lower() != ".vdx" or f.suffix.lower() != ".vsdx":
        raise ValueError("Expected .vsdx -> .vdx")
    fonts = list(DEFAULT_FONTS)
    with ZipFile(f) as z:
        if len(set(z.namelist())) != len(z.namelist()):
            raise ValueError("Duplicate package parts")
        if any(n.lower().startswith(("visio/media/", "visio/embeddings/", "visio/masters/"))
               or "vbaproject" in n.lower() for n in z.namelist()):
            raise ValueError("Embedded objects or masters require native Visio")
        index = "visio/pages/pages.xml"
        pages = E.fromstring(z.read(index))
        if len(pages) != 1 or pages[0].tag != VIS + "Page":
            raise ValueError("Only single-page vector drawings supported")
        ref = pages[0].find(VIS + "Rel")
        rid = ref.get(RID) if ref is not None else None
        rels = E.fromstring(z.read("visio/pages/_rels/pages.xml.rels"))
        links = [x for x in rels.findall(REL + "Relationship") if x.get("Id") == rid]
        if (not rid or len(links) != 1 or links[0].get("Type") != VREL + "page"
                or links[0].get("TargetMode", "Internal") != "Internal"):
            raise ValueError("Expected one internal page relationship")
        r = E.fromstring(z.read(_target(index, links[0].get("Target", ""))))
        if r.tag != VIS + "PageContents" or r.find(VIS + "Shapes") is None:
            raise ValueError("Expected a drawing page with shapes")
        clean(r)
        p = clean(pages[0])
        if p.find("PageSheet") is None:
            raise ValueError("Missing PageSheet")
    allowed = set("PageContents Shapes Shape Cell Section Row Text cp pp".split())
    ids = set()
    for item in r.iter():
        if item.tag not in allowed:
            raise ValueError("Unsupported element: " + item.tag)
        if item.tag == "Row" and item.get("T") not in (
            None,
            "MoveTo",
            "LineTo",
            "Ellipse",
        ):
            raise ValueError("Unsupported geometry: " + item.get("T"))
        if item.tag == "Shape":
            sid = item.get("ID")
            if not sid or sid in ids:
                raise ValueError("Missing or duplicate shape ID")
            ids.add(sid)
            if (
                item.get("Type") not in ("Shape", "Group")
                or "Master" in item.attrib or "MasterShape" in item.attrib
                or any(
                    item.get(k, "0") != "0"
                    for k in ("LineStyle", "TextStyle", "FillStyle")
                )
            ):
                raise ValueError(
                    "Requires explicit vector shapes without inherited styles"
                )
            extra = {c.get("N") for c in item.findall("Cell")} - set(
                " ".join(groups.values()).split()
            )
            if extra:
                raise ValueError("Unsupported shape cells: " + str(extra))
        if item.tag == "Cell" and (not item.get("N") or item.get("V") is None):
            raise ValueError("Expected explicit cell names and values")
        if item.tag == "Cell" and item.get("N") in ("Font", "AsianFont"):
            face = item.get("V")
            if not face.strip() or face.isdecimal():
                raise ValueError("Use explicit font family names")
            if face not in fonts:
                fonts.append(face)
    doc = E.Element(
        "VisioDocument",
        xmlns="http://schemas.microsoft.com/visio/2003/core",
        **{"{http://www.w3.org/XML/1998/namespace}space": "preserve"},
    )
    faces = E.SubElement(doc, "FaceNames")
    for i, n in enumerate(fonts):
        E.SubElement(faces, "FaceName", ID=str(i), Name=n)
    E.SubElement(
        E.SubElement(doc, "StyleSheets"),
        "StyleSheet",
        ID="0",
        NameU="No Style",
        Name="No Style",
    )
    page = E.SubElement(E.SubElement(doc, "Pages"), "Page", dict(p.attrib))
    cells(
        p.find("PageSheet"),
        E.SubElement(E.SubElement(page, "PageSheet"), "PageProps"),
        fonts,
        "PageWidth PageHeight ShdwOffsetX ShdwOffsetY PageScale DrawingScale DrawingSizeType DrawingScaleType InhibitSnap",
    )
    shapes(r, page, fonts)
    for section, order in dict(
        **groups,
        Char="Font Color Style FontScale Size Letterspace AsianFont LangID",
        Para="IndFirst IndLeft IndRight SpLine SpBefore SpAfter HorzAlign",
    ).items():
        for el in doc.iter(section):
            el[:] = sorted(el, key=lambda n: order.split().index(n.tag))

    data = E.tostring(doc, encoding="UTF-8", xml_declaration=True)
    rr = clean(E.fromstring(data))
    for tag in ("Text", "Shape"):
        if [
            (t.get("ID"), "".join(t.itertext()) if tag == "Text" else "")
            for t in r.iter(tag)
        ] != [
            (t.get("ID"), "".join(t.itertext()) if tag == "Text" else "")
            for t in rr.iter(tag)
        ]:
            raise ValueError("Conversion changed " + tag)
    if not list(r.iter("Shape")) or len(r.findall(".//Section[@N='Geometry']")) != len(
        list(rr.iter("Geom"))
    ):
        raise ValueError("Missing shapes or geometry")
    target.parent.mkdir(parents=True, exist_ok=True)
    with target.open("xb") as stream:
        stream.write(data)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("target", type=Path)
    args = parser.parse_args()
    try:
        rebuild(args.source, args.target)
    except (BadZipFile, OSError, E.ParseError, KeyError, ValueError, RuntimeError) as error:
        parser.exit(1, f"VDX rebuild stopped: {error}\n")
    print(f"Saved {args.target} (XML checks only)")
