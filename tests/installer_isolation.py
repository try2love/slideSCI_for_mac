"""Exercise the installer filesystem and rollback with a simulated PowerPoint registry."""
from pathlib import Path
import shlex
import shutil
import subprocess
import tempfile

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "dist/安装 SlideSCI.app/Contents/Resources"

with tempfile.TemporaryDirectory(dir=ROOT/".tmp",prefix="installer-test-") as tmp:
    base = Path(tmp)
    office, scripts = base/"Office", base/"Application Scripts"
    user_content = office/"User Content.localized/Add-Ins.localized"
    onekey = user_content/"PPTEnhance/PPTEnhance.ppam"
    onekey.parent.mkdir(parents=True); onekey.write_bytes(b"separate plugin")
    scripts.mkdir()
    unrelated = scripts/"OtherPlugin.scpt"; unrelated.write_bytes(b"unrelated")
    bundle = base/"installer"; bundle.mkdir()
    kit = bundle/"kit"; kit.mkdir()
    for tool in ("pandoc","SlideSCIHelper"):
        p = kit/tool; p.write_text("first"); p.chmod(0o755)
    (kit/"SlideSCIKit.id").write_text("release1")
    shutil.copy2(SOURCE/"SlideSCI.ppam",bundle)
    shutil.copy2(SOURCE/"SlideSCIBridge.scpt",bundle)
    control = base/"simulate.py"
    control.write_text('''#!/usr/bin/env python3
import sys
from pathlib import Path
base = Path(__file__).parent
state = base/"registry"
op = sys.argv[2]
current = state.read_text() if state.exists() else "absent"
if op == "state": print(current)
elif op == "enable":
    if (base/"fail-enable").exists(): sys.exit(1)
    state.write_text("true/true")
elif op == "unload": state.write_text("false/true")
elif op == "restore": state.write_text(sys.argv[4])
elif op == "remove": state.unlink(missing_ok=True)
''')
    control.chmod(0o755)
    script = (ROOT/"installer/install.zsh").read_text().replace('office="$HOME/Library/Group Containers/UBF8T346G9.Office"', "office=" + shlex.quote(str(office)))
    script = script.replace('scripts_dir="$HOME/Library/Application Scripts/com.microsoft.Powerpoint"', "scripts_dir=" + shlex.quote(str(scripts)))
    script = script.replace('/usr/bin/osascript "$resources/ManagePowerPoint.scpt"', shlex.quote(str(control))+' "$resources/ManagePowerPoint.scpt"')
    test = bundle/"install.zsh"; test.write_text(script)
    def run():
        return subprocess.run(["/bin/zsh",test],capture_output=True)
    installed = user_content/"SlideSCI/SlideSCI.ppam"
    assert run().returncode == 0 and (base/"registry").read_text() == "true/true"
    assert installed.read_bytes() == (SOURCE/"SlideSCI.ppam").read_bytes()
    assert (scripts/"SlideSCIKit/OfficeWorkPath.txt").read_text().strip() == str(office/"SlideSCI-Mac/Temporary")
    assert run().returncode == 0
    (kit/"SlideSCIKit.id").write_text("release2")
    (bundle/"SlideSCI.ppam").write_bytes(b"candidate")
    (base/"fail-enable").touch()
    failed = run()
    assert failed.returncode != 0
    assert (base/"registry").read_text()=="true/true", ((base/"registry").read_text(),failed.stderr,failed.stdout)
    assert installed.read_bytes() == (SOURCE/"SlideSCI.ppam").read_bytes()
    assert (scripts/"SlideSCIKit/SlideSCIKit.id").read_text() == "release1"
    assert onekey.read_bytes()==b"separate plugin" and unrelated.read_bytes()==b"unrelated"
    print("Simulated registration: install, identical reinstall, failed-update rollback and preservation of other plugins passed.")
