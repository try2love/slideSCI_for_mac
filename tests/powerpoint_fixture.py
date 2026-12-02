"""Create a macro-free deck for actual Ribbon clicks and print the saved native geometry."""
from pathlib import Path
import argparse
from html import escape
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

ROOT = Path(__file__).resolve().parents[1]
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def add_box(tree, n, name, color, x, y, w, h):
    tree.append(ET.fromstring(f'''<p:sp xmlns:p="{P}" xmlns:a="{A}"><p:nvSpPr><p:cNvPr id="{n}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="{x*12700}" y="{y*12700}"/><a:ext cx="{w*12700}" cy="{h*12700}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
<a:solidFill><a:srgbClr val="{color}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="zh-CN" sz="2000"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>{escape(name)}</a:t></a:r></a:p></p:txBody></p:sp>'''))


def create(path):
    with ZipFile(ROOT/"tools/blank.pptx") as z: parts={k:z.read(k) for k in z.namelist()}
    slide=ET.fromstring(parts["ppt/slides/slide1.xml"])
    tree=slide.find(".//{"+P+"}spTree")
    for child in list(tree)[2:]: tree.remove(child)
    add_box(tree,11,"参考对象","224C63",90,95,180,70)
    add_box(tree,12,"目标对象","C2663E",330,215,140,65)
    add_box(tree,13,"第三对象","43796E",570,310,150,80)
    parts["ppt/slides/slide1.xml"]=ET.tostring(slide,encoding="utf-8")
    layout=next(n.split("/")[-1] for n,b in parts.items() if n.startswith("ppt/slideLayouts/slideLayout") and n.endswith(".xml") and ET.fromstring(b).get("type")=="blank")
    rel=ET.fromstring(parts["ppt/slides/_rels/slide1.xml.rels"])
    for item in rel:
        if item.get("Type")==R+"/slideLayout":item.set("Target","../slideLayouts/"+layout)
    parts["ppt/slides/_rels/slide1.xml.rels"]=ET.tostring(rel)
    with ZipFile(path,"x",ZIP_DEFLATED) as z:
        for k,b in parts.items():z.writestr(k,b)


def inspect(path):
    with ZipFile(path) as z:
        slide=ET.fromstring(z.read("ppt/slides/slide1.xml"))
    for obj in list(slide.find(".//{"+P+"}spTree"))[2:]:
        name=obj.find(".//{"+P+"}cNvPr")
        source=obj.find(".//{"+A+"}xfrm")
        if name is None or source is None:continue
        box=[round(int(v)/12700,2) for elem in list(source)[:2] for v in elem.attrib.values()]
        text="".join(n.text or "" for n in obj.iter("{"+A+"}t"))
        print(name.get("name"),box,text[:100])


def verify(path):
    """Check the saved PowerPoint result of Ribbon clicks and HostAcceptance."""
    with ZipFile(path) as z:
        assert z.testzip() is None
        assert "ppt/vbaProject.bin" not in z.namelist(), "The fixture must remain an ordinary PPTX"
        first = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        second = ET.fromstring(z.read("ppt/slides/slide2.xml"))
    objects = list(first.find(".//{" + P + "}spTree"))[2:]
    target = next(n for n in objects if n.find(".//{" + P + "}cNvPr").get("name") == "目标对象")
    width = int(target.find(".//{" + A + "}xfrm/{" + A + "}ext").get("cx")) / 12700
    assert abs(width - 180) < 0.01, "Ribbon width transfer failed"
    text = ["".join(n.text or "" for n in obj.iter("{" + A + "}t")) for obj in objects]
    assert "图片标题" in text and "A" in text, "Ribbon title or label is missing"
    tables = second.findall(".//{" + A + "}tbl")
    formulas = second.findall(".//{" + M + "}oMath")
    assert len(tables) == 1 and len(formulas) == 1, "Native table or formula did not survive saving"
    assert second.find(".//{" + M + "}f") is not None, "The native fraction is missing"
    assert second.find(".//{" + M + "}rad") is not None, "The native radical is missing"
    assert ["".join(n.itertext()) for n in tables[0].iter("{" + A + "}t")] == ["通道", "强度", "GFP", "42"]
    assert second.find(".//{" + P + "}pic") is None, "Rich content must stay editable"
    print("Saved ordinary PPTX passed Ribbon title, label, width, native table and native formula checks.")


if __name__=="__main__":
    p=argparse.ArgumentParser();p.add_argument("action",choices=("create","inspect","verify"));p.add_argument("path",type=Path)
    a=p.parse_args();{"create":create,"inspect":inspect,"verify":verify}[a.action](a.path)
