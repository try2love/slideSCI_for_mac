"""Exercise the shipped AppleScript transport with literal and large UTF-8 input."""
from pathlib import Path
import subprocess
import tempfile

ROOT = Path(__file__).resolve().parents[1]


def main():
    work = ROOT / ".tmp"
    work.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="bridge-regression-", dir=work) as temporary:
        directory = Path(temporary)
        bridge = (ROOT / "installer/SlideSCIBridge.applescript").read_text()
        # Echo the request file so byte equality tests the real transport without a UI.
        bridge = bridge.replace(
            'set binaryPath to parentPath & "SlideSCIKit/SlideSCIHelper.app/Contents/MacOS/SlideSCIHelper"',
            'set binaryPath to "/bin/cat"',
        )
        script = directory / "transport.applescript"
        script.write_text(
            bridge
            + '\non run argv\n'
            + '    set inputText to read (POSIX file (item 1 of argv)) as «class utf8»\n'
            + '    return dispatch(inputText)\n'
            + 'end run\n'
        )
        payloads = [
            "scratch",
            "中文\t'quoted' \"$HOME\" `uname` $(uname) %s \\\r\n🙂",
            ("多行中文与数学 $\\frac{a}{b}$ 🧬\n" * 6000) + "末尾\t",
        ]
        for index, payload in enumerate(payloads, 1):
            source = directory / f"request-{index}.txt"
            source.write_text(payload)
            result = subprocess.run(
                ["/usr/bin/osascript", str(script), str(source)],
                capture_output=True,
                timeout=45,
                check=True,
            )
            assert result.stdout == (payload + "\n").encode(), (
                f"Payload {index} changed during AppleScript transport"
            )
    print("AppleScript transport passed literal shell syntax, UTF-8 and large payload checks.")


if __name__ == "__main__":
    main()
