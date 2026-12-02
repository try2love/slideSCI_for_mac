#!/usr/bin/env python3
"""Fetch the two unmodified Pandoc release slices into this project and verify their SHA-256."""
import hashlib
from pathlib import Path
import shutil
import subprocess
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
EXPECTED = {"arm64":"58d6593884fec9d4424b641b92503c316d9c36decb2891ff8d73ae74dd3b6304",
            "x86_64":"891708579061e7b1c1a6ce0df30ebb3cb2b6d0ca045ed3c8554ab830c1e0c270"}

if __name__ == "__main__":
    tmp = ROOT / ".tmp/pandoc"
    tmp.mkdir(parents=True, exist_ok=True)
    binaries = []
    for arch, digest in EXPECTED.items():
        name = f"pandoc-3.14-{arch}-macOS.zip"
        archive = tmp / name
        subprocess.run(["curl", "-fLsS", "--max-time", "240", "-o", archive,
                        "https://github.com/jgm/pandoc/releases/download/3.14/" + name], check=True)
        if hashlib.sha256(archive.read_bytes()).hexdigest() != digest:
            raise ValueError("Unexpected checksum for " + name)
        binary = tmp / ("pandoc-" + arch)
        with ZipFile(archive) as z, z.open(f"pandoc-3.14-{arch}/bin/pandoc") as src, binary.open("wb") as dest:
            shutil.copyfileobj(src, dest)
        binaries.append(binary)
    output = tmp / "pandoc-universal"
    subprocess.run(["lipo", "-create", *binaries, "-output", output], check=True)
    output.chmod(0o755); output.replace(ROOT / "vendor/pandoc")
