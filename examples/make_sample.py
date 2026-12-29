"""Create a minimal synthetic input to exercise the XML path without Office."""
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

VIS = "http://schemas.microsoft.com/office/visio/2012/main"
RID = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
VREL = "http://schemas.microsoft.com/visio/2010/relationships/"


def relationship(kind, target):
    return (f'<Relationships xmlns="{REL}"><Relationship Id="rId1" '
            f'Type="{VREL}{kind}" Target="{target}"/></Relationships>')


def box(sid, center, label, color):
    points = [(0, 0), (2, 0), (2, 1), (0, 1), (0, 0)]
    rows = "".join(
        f'<Row T="{"MoveTo" if i == 1 else "LineTo"}" IX="{i}">'
        f'<Cell N="X" V="{x}"/><Cell N="Y" V="{y}"/></Row>'
        for i, (x, y) in enumerate(points, 1)
    )
    return f"""<Shape ID="{sid}" Type="Shape">
    <Cell N="PinX" V="{center}"/><Cell N="PinY" V="1.5"/>
    <Cell N="Width" V="2"/><Cell N="Height" V="1"/>
    <Cell N="LocPinX" V="1"/><Cell N="LocPinY" V="0.5"/>
    <Cell N="LineColor" V="#28475F"/><Cell N="LineWeight" V="0.015"/>
    <Cell N="LinePattern" V="1"/><Cell N="FillPattern" V="1"/>
    <Cell N="FillForegnd" V="{color}"/><Cell N="VerticalAlign" V="1"/>
    <Section N="Character"><Row IX="0"><Cell N="Font" V="Calibri"/>
    <Cell N="AsianFont" V="SimSun"/><Cell N="Size" V="0.18"/></Row></Section>
    <Section N="Paragraph"><Row IX="0"><Cell N="HorzAlign" V="1"/></Row></Section>
    <Section N="Geometry" IX="0">{rows}</Section>
    <Text><cp IX="0"/><pp IX="0"/>{label}</Text></Shape>"""


def parts():
    return {
        "[Content_Types].xml": (
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/visio/document.xml" ContentType="application/vnd.ms-visio.drawing.main+xml"/>'
            '<Override PartName="/visio/pages/pages.xml" ContentType="application/vnd.ms-visio.pages+xml"/>'
            '<Override PartName="/visio/pages/page1.xml" ContentType="application/vnd.ms-visio.page+xml"/>'
            '</Types>'),
        "_rels/.rels": relationship("document", "visio/document.xml"),
        "visio/document.xml": f'<VisioDocument xmlns="{VIS}"/>',
        "visio/_rels/document.xml.rels": relationship("pages", "pages/pages.xml"),
        "visio/pages/pages.xml": (
            f'<Pages xmlns="{VIS}" xmlns:r="{RID}"><Page ID="0" Name="Sample" NameU="Sample">'
            '<PageSheet><Cell N="PageWidth" V="6"/><Cell N="PageHeight" V="3"/></PageSheet>'
            '<Rel r:id="rId1"/></Page></Pages>'),
        "visio/pages/_rels/pages.xml.rels": relationship("page", "page1.xml"),
        "visio/pages/page1.xml": (
            f'<PageContents xmlns="{VIS}"><Shapes>'
            + box(1, 1.75, "Input 输入", "#D4EDFF")
            + box(2, 4.25, "Output 输出", "#CFEEE3")
            + '</Shapes></PageContents>'),
    }


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("target", type=Path, nargs="?", default=Path("sample.vsdx"))
    path = parser.parse_args().target
    with ZipFile(path, "x", compression=ZIP_DEFLATED) as archive:
        for name, data in parts().items():
            archive.writestr(name, data)
    print(path)
