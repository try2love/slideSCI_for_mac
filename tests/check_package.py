"""Check the shipped Ribbon topology and produce a fixture with nonsequential slide names."""
import argparse
import plistlib
from pathlib import Path
import struct
import zlib
from zipfile import ZipFile, ZIP_DEFLATED
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"


def check_ppam(path):
    with ZipFile(path) as z:
        assert z.testzip() is None
        ribbon = ET.fromstring(z.read("customUI/customUI14.xml"))
        ids = [n.get("id") for n in ribbon.iter() if n.get("id")]
        assert len(ids) == len(set(ids))
        assert [t.get("label") for t in ribbon.findall(".//{*}tab")] == ["SlideSCI", "SlideSCI(2)"]
        assert [len(t.findall("{*}group")) for t in ribbon.findall(".//{*}tab")] == [8, 2]
        assert len(ribbon.findall(".//{*}button")) == 86
        assert {"sci_aboutGroup", "sci_donate", "sci_github", "sci_version"}.isdisjoint(ids)
        for control in ribbon.iter():
            if "tag" in control.attrib:
                assert control.get("id").removeprefix("sci_").removeprefix("main_") == control.get("tag")
        images = {n.get("image") for n in ribbon.iter() if n.get("image")}
        rels = {n.get("Id"): n.get("Target") for n in ET.fromstring(z.read("customUI/_rels/customUI14.xml.rels"))}
        assert images == set(rels) and len(images) == 27
        for target in rels.values():
            assert z.read("customUI/"+target).startswith(b"\x89PNG")
        assert z.read("ppt/vbaProject.bin").startswith(bytes.fromhex("d0cf11e0a1b11ae1"))
        for name in ("_rels/.rels", "ppt/_rels/presentation.xml.rels", "customUI/customUI14.xml"):
            assert b"PPTEnhance" not in z.read(name)
        assert b"addin.macroEnabled.main+xml" in z.read("[Content_Types].xml")
    print("PowerPoint package: two tabs, 10 groups, 86 buttons, 27 original icons")


def check_helper():
    kit = ROOT / "dist/安装 SlideSCI.app/Contents/Resources/kit"
    app = kit / "SlideSCIHelper.app"
    info = plistlib.loads((app / "Contents/Info.plist").read_bytes())
    assert info["CFBundleIdentifier"] == "org.slidesci.mac.helper"
    assert info["LSUIElement"] is True
    assert (kit / "SlideSCIHelper").resolve() == app / "Contents/MacOS/SlideSCIHelper"
    manifest = (kit / "SlideSCIKit.id").read_text()
    assert "SlideSCIHelper.app/Contents/Info.plist" in manifest
    assert "SlideSCIHelper.app/Contents/MacOS/SlideSCIHelper" in manifest
    print("Native helper: identified Mac application bundle and compatible executable entry")


def fixture(out):
    out.mkdir(parents=True, exist_ok=True)
    def chunk(kind, payload):
        data = kind + payload
        return struct.pack(">I",len(payload)) + data + struct.pack(">I",zlib.crc32(data)&0xffffffff)
    media = (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR",struct.pack(">IIBBBBB",2,1,8,2,0,0,0)) +
             chunk(b"IDAT",zlib.compress(b"\0\xff\0\x12\x08\x55\xff")) + chunk(b"IEND",b""))
    (out/"media-expected.png").write_bytes(media)
    # A 16-bit OME-TIFF with explicit physical calibration and known signal values.
    ome = b'<OME><Image><Pixels PhysicalSizeX="2" PhysicalSizeXUnit="um" PhysicalSizeY="4" PhysicalSizeYUnit="um"/></Image></OME>\0'
    count = 11
    extra = 8+2+12*count+4
    raster = extra + len(ome)
    def tag(k, kind, n, val):
        return struct.pack("<HHI",k,kind,n)+(struct.pack("<H",val)+b"\0\0" if kind==3 else struct.pack("<I",val))
    tags = [tag(256,4,1,2),tag(257,4,1,2),tag(258,3,1,16),tag(259,3,1,1),tag(262,3,1,1),
            tag(270,2,len(ome),extra),tag(273,4,1,raster),tag(277,3,1,1),tag(278,4,1,2),tag(279,4,1,8),tag(339,3,1,1)]
    (out/"calibrated.tiff").write_bytes(b"II"+struct.pack("<HIH",42,8,count)+b"".join(tags)+struct.pack("<I",0)+ome+struct.pack("<4H",1000,2000,3000,4000))
    with ZipFile(ROOT/"tools/blank.pptx") as z:
        parts = {n:z.read(n) for n in z.namelist()}
    rels = ET.fromstring(parts["ppt/_rels/presentation.xml.rels"])
    for r in rels:
        if r.get("Type") == R+"/slide":
            r.set("Target", "slides/slide77.xml")
    parts["ppt/_rels/presentation.xml.rels"] = ET.tostring(rels)
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(b"/slides/slide1.xml",b"/slides/slide77.xml")
    page = ET.fromstring(parts.pop("ppt/slides/slide1.xml"))
    tree = page.find(f".//{{{P}}}spTree")
    pic = ET.fromstring(f'<p:pic xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"><p:nvPicPr><p:cNvPr id="37" name="细胞.png"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdMedia"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="254000" cy="127000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')
    tree.append(pic)
    parts["ppt/slides/slide77.xml"] = ET.tostring(page)
    sr = ET.fromstring(parts.pop("ppt/slides/_rels/slide1.xml.rels"))
    ET.SubElement(sr,f"{{{PKG}}}Relationship",Id="rIdMedia",Type=R+"/image",Target="../media/microscopy.png")
    parts["ppt/slides/_rels/slide77.xml.rels"] = ET.tostring(sr)
    parts["ppt/media/microscopy.png"] = media
    with ZipFile(out/"fixture.pptx","w",ZIP_DEFLATED) as z:
        for name,data in parts.items(): z.writestr(name,data)


if __name__ == "__main__":
    parser=argparse.ArgumentParser()
    parser.add_argument("--fixture",type=Path)
    args=parser.parse_args()
    check_ppam(ROOT/"dist/SlideSCI.ppam")
    check_helper()
    if args.fixture: fixture(args.fixture)
