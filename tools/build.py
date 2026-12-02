#!/usr/bin/env python3
"""Build SlideSCI's independent PowerPoint package and universal Mac installer."""
import argparse
import hashlib
from pathlib import Path
import plistlib
import re
import shutil
import subprocess
import tempfile
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

from vba_project import build_project, load_modules

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
WORK = ROOT / ".tmp"
DIST = ROOT / "dist"
TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def xml(node, ns):
    ET.register_namespace("", ns)
    return ET.tostring(node, encoding="utf-8", xml_declaration=True)


def relationship(parts, path, rid, kind, target):
    tree = ET.fromstring(parts[path])
    ET.SubElement(tree, f"{{{RELS}}}Relationship", Id=rid, Type=kind, Target=target)
    parts[path] = xml(tree, RELS)


def make_package(output, fixture=None):
    modules = load_modules(SRC / "vba")
    classes = {p.stem for p in (SRC / "vba").glob("*.cls")}
    if fixture:
        modules[fixture.stem] = fixture.read_text()
    ribbon = (SRC / "ribbon/customUI.xml").read_bytes()
    ui = ET.fromstring(ribbon)
    callbacks = {v for n in ui.iter() for k, v in n.attrib.items() if k.startswith(("on", "get"))}
    public = {n for mod in modules.values() for n in re.findall(r"^Public (?:Sub|Function) (\w+)\(", mod, re.M)}
    if callbacks - public:
        raise ValueError(f"Missing callbacks: {callbacks - public}")
    with ZipFile(ROOT / "tools/blank.pptx") as z:
        parts = {n: z.read(n) for n in z.namelist()}
    ct = ET.fromstring(parts["[Content_Types].xml"])
    base = "presentation" if fixture else "addin"
    next(n for n in ct if n.get("PartName") == "/ppt/presentation.xml").set("ContentType", f"application/vnd.ms-powerpoint.{base}.macroEnabled.main+xml")
    ET.SubElement(ct, f"{{{TYPES}}}Override", PartName="/ppt/vbaProject.bin", ContentType="application/vnd.ms-office.vbaProject")
    if not any(n.get("Extension") == "png" for n in ct):
        ET.SubElement(ct, f"{{{TYPES}}}Default", Extension="png", ContentType="image/png")
    parts["[Content_Types].xml"] = xml(ct, TYPES)
    parts["ppt/vbaProject.bin"] = build_project(modules, project_name="SlideSCIFixture" if fixture else "SlideSCIMac", classes=classes)
    parts["customUI/customUI14.xml"] = ribbon
    image_rels = ET.Element(f"{{{RELS}}}Relationships")
    for icon in sorted({n.get("image") for n in ui.iter() if n.get("image")}):
        target = f"images/{icon}.png"
        parts["customUI/" + target] = (SRC / "ribbon/icons" / (icon + ".png")).read_bytes()
        ET.SubElement(image_rels, f"{{{RELS}}}Relationship", Id=icon, Target=target, Type=OFFICE+"/image")
    parts["customUI/_rels/customUI14.xml.rels"] = xml(image_rels, RELS)
    relationship(parts, "_rels/.rels", "rIdSlideSCIRibbon", "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility", "customUI/customUI14.xml")
    relationship(parts, "ppt/_rels/presentation.xml.rels", "rIdSlideSCIVBA", "http://schemas.microsoft.com/office/2006/relationships/vbaProject", "vbaProject.bin")
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=output.parent, delete=False) as f:
        tmp = Path(f.name)
    try:
        with ZipFile(tmp, "w") as z:
            for name, data in parts.items():
                info = ZipInfo(name, (2000, 1, 1, 0, 0, 0))
                z.writestr(info, data, compress_type=ZIP_DEFLATED)
        tmp.chmod(0o644)
        tmp.replace(output)
    finally:
        tmp.unlink(missing_ok=True)


def call(*args):
    subprocess.run([str(a) for a in args], check=True)


def stage_file(path, dest):
    # clonefile/copyfile on APFS avoids repeated full copies of the bundled converter.
    call("/bin/cp", "-c", path, dest)


def installer():
    app = DIST / "安装 SlideSCI.app"
    contents = app / "Contents"
    res = contents / "Resources"
    binary = contents / "MacOS/SlideSCIInstaller"
    kit = res / "kit"
    kit.mkdir(parents=True, exist_ok=True)
    binary.parent.mkdir(parents=True, exist_ok=True)
    cache = WORK / "swift-cache"
    sources = sorted((SRC / "native").glob("*.swift"))
    targets = []
    for arch in ("arm64", "x86_64"):
        target = WORK / f"SlideSCIHelper-{arch}"
        call("xcrun", "swiftc", "-O", "-swift-version", "5", "-module-cache-path", cache, "-target", arch+"-apple-macos15", *sources, "-o", target)
        targets.append(target)
    helper_app = kit / "SlideSCIHelper.app"
    helper_contents = helper_app / "Contents"
    helper_binary = helper_contents / "MacOS/SlideSCIHelper"
    helper_binary.parent.mkdir(parents=True, exist_ok=True)
    call("lipo", "-create", *targets, "-output", helper_binary)
    with (helper_contents / "Info.plist").open("wb") as f:
        plistlib.dump({"CFBundleIdentifier": "org.slidesci.mac.helper", "CFBundleName": "SlideSCI",
                      "CFBundleExecutable": "SlideSCIHelper", "CFBundlePackageType": "APPL",
                      "CFBundleVersion": "1", "LSMinimumSystemVersion": "15.0", "LSUIElement": True}, f)
    call("codesign", "--force", "--sign", "-", "--timestamp=none", helper_app)
    call("codesign", "--verify", "--strict", "--all-architectures", helper_app)
    helper_entry = kit / "SlideSCIHelper"
    helper_entry.unlink(missing_ok=True)
    helper_entry.symlink_to("SlideSCIHelper.app/Contents/MacOS/SlideSCIHelper")
    call("xcrun", "clang", "-fobjc-arc", "-O2", "-arch", "arm64", "-arch", "x86_64", "-mmacosx-version-min=15.0", "-framework", "AppKit", ROOT / "installer/Installer.m", "-o", binary)
    for name in ("pandoc", "mathjax-svg.min.js"):
        stage_file(ROOT / "vendor" / name, kit / name)
    with (kit / "SlideSCIKit.id").open("w") as marker:
        for p in sorted(kit.rglob("*")):
            if p.is_file() and p.name != "SlideSCIKit.id":
                marker.write(hashlib.sha256(p.read_bytes()).hexdigest() + "  " + str(p.relative_to(kit)) + "\n")
    for name in ("install.zsh",):
        shutil.copy2(ROOT / "installer" / name, res / name)
    for source, output in (("SlideSCIBridge", "SlideSCIBridge"), ("ManagePowerPoint", "ManagePowerPoint")):
        script_source = ROOT / "installer" / (source + ".applescript")
        compiled = WORK / (output + ".scpt")
        if not compiled.exists() or compiled.stat().st_mtime < script_source.stat().st_mtime:
            call("/usr/bin/osacompile", "-o", compiled, script_source)
        shutil.copy2(compiled, res / compiled.name)
    shutil.copy2(DIST / "SlideSCI.ppam", res)
    with (contents / "Info.plist").open("wb") as f:
        plistlib.dump({"CFBundleIdentifier":"org.slidesci.mac.installer", "CFBundleName":"安装 SlideSCI","CFBundleExecutable":"SlideSCIInstaller",
                      "CFBundlePackageType":"APPL","CFBundleVersion":"1","CFBundleShortVersionString":"0.1","LSMinimumSystemVersion":"15.0",
                      "NSAppleEventsUsageDescription":"向 Microsoft PowerPoint 注册 SlideSCI 顶部选项卡。"},f)
    call("codesign", "--force", "--sign", "-", "--timestamp=none", app)
    call("codesign", "--verify", "--strict", "--all-architectures", app)
    package = WORK / "release" / "SlideSCI for Mac"
    package.mkdir(parents=True,exist_ok=True)
    call("/usr/bin/ditto", app, package / app.name)
    for path in ("README.md", "LICENSE", "NOTICE.md"):
        shutil.copy2(ROOT / path, package / path)
    shutil.copytree(ROOT / "docs", package / "docs", dirs_exist_ok=True)
    licenses = package / "licenses"
    licenses.mkdir(exist_ok=True)
    for path in (ROOT / "vendor").glob("*LICENSE*"):
        shutil.copy2(path,licenses/path.name)
    source_zip = package / "SlideSCI-Mac-Source.zip"
    with ZipFile(source_zip, "w", compression=ZIP_DEFLATED) as z:
        for parent in ("installer", "src", "tools", "tests", "vendor", "docs"):
            for file in sorted((ROOT / parent).rglob("*")):
                if file.is_file() and file.name != "pandoc" and "__pycache__" not in file.parts:
                    z.write(file, file.relative_to(ROOT))
        for name in ("README.md","LICENSE","NOTICE.md",".gitignore"):
            z.write(ROOT / name, name)
    call("ditto", "-c", "-k", "--keepParent", "--norsrc", package, DIST / "SlideSCI-for-Mac.zip")


if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--ppam-only", action="store_true")
    args = p.parse_args()
    DIST.mkdir(exist_ok=True); WORK.mkdir(exist_ok=True)
    make_package(DIST / "SlideSCI.ppam")
    if not args.ppam_only:
        installer()
    print(DIST)
