"""Encode original standard VBA modules using Microsoft's MS-OVBA file format."""

from collections import defaultdict, deque
from pathlib import Path
import re
import struct
import uuid

from vba_cfb import compound_file


PROJECT_NAME = "SlideSCIMac"
NAME = re.compile(r"[A-Za-z][A-Za-z_0-9]{0,30}\Z")
NAME_ATTRIBUTE = re.compile(r'^\s*Attribute\s+VB_Name\s*=\s*"([^"]+)"\s*$', re.I)
OFFICE_LIBID = (
    r"*\H{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#mso.tlb#"
    "Microsoft Office 16.0 Object Library"
)


def u16(n):
    return struct.pack("<H", n)


def u32(n):
    return struct.pack("<I", n)


def record(identifier, value=b""):
    return u16(identifier) + u32(len(value)) + value


def compressed(data):
    """MS-OVBA 2.4.1. Encode chunks independently, with LZ copy tokens."""
    output = bytearray(b"\x01")
    for start in range(0, len(data), 4096):
        chunk = data[start:start + 4096]
        payload = bytearray()
        matches = defaultdict(lambda: deque(maxlen=32))
        pos = 0
        while pos < len(chunk):
            flag_index = len(payload)
            payload.append(0)
            for bit in range(8):
                if pos == len(chunk):
                    break
                prefix = chunk[pos:pos + 3]
                offset_bits = max(4, (pos - 1).bit_length())
                limit = min(len(chunk) - pos, (1 << (16 - offset_bits)) + 2)
                best_length, best_offset = 0, 0
                if len(prefix) == 3:
                    for previous in reversed(matches[prefix]):
                        length = 3
                        while length < limit and chunk[previous + length] == chunk[pos + length]:
                            length += 1
                        if length > best_length:
                            best_length, best_offset = length, pos - previous
                        if best_length == limit:
                            break
                if best_length >= 3:
                    payload[flag_index] |= 1 << bit
                    payload.extend(u16(((best_offset - 1) << (16 - offset_bits)) | (best_length - 3)))
                    next_pos = pos + best_length
                else:
                    payload.append(chunk[pos])
                    next_pos = pos + 1
                for at in range(pos, next_pos):
                    matches[chunk[at:at + 3]].append(at)
                pos = next_pos
        if len(payload) > 4096 or (len(chunk) == 4096 and len(payload) == 4096):
            # MS-OVBA 2.4.1.3.8 specifies zero padding for a short raw chunk.
            output.extend(u16(0x3FFF) + chunk.ljust(4096, b"\0"))
        else:
            output.extend(u16(0xB000 | (len(payload) - 1)) + payload)
    return bytes(output)


def load_modules(directory):
    modules = {}
    used = {"dir", "_vba_project", "project", "projectwm"}
    for path in sorted(p for p in Path(directory).iterdir() if p.suffix in (".bas", ".cls")):
        name = path.stem
        if not NAME.fullmatch(name) or name.casefold() in used:
            raise ValueError(f"Invalid or duplicate standard module name: {name}")
        used.add(name.casefold())
        source = path.read_text(encoding="utf-8-sig")
        lines = source.splitlines()
        if lines and NAME_ATTRIBUTE.match(lines[0]):
            if NAME_ATTRIBUTE.fullmatch(lines[0]).group(1) != name:
                raise ValueError(f"The VB_Name attribute differs from the file name: {path}")
        else:
            lines.insert(0, f'Attribute VB_Name = "{name}"')
        if any(NAME_ATTRIBUTE.fullmatch(line) for line in lines[1:]):
            raise ValueError(f"Unexpected second VB_Name attribute: {path}")
        modules[name] = "\n".join(lines) + "\n"
    if not modules:
        raise ValueError(f"No standard .bas modules found in {directory}")
    return modules


def project_directory(names, codepage, project_name=PROJECT_NAME, classes=()):
    # The installed 64-bit PowerPoint for Mac writes SysKind 3 and the
    # portable mso.tlb reference. Built-in VBA and PowerPoint are implicit.
    info = b"".join((
        record(0x01, u32(3)), record(0x4A, u32(0x20000)),
        record(0x02, u32(0x409)), record(0x14, u32(0x409)),
        record(0x03, u16(codepage)), record(0x04, project_name.encode("ascii")),
        record(0x05), record(0x40), record(0x06), record(0x3D),
        record(0x07, u32(0)), record(0x08, u32(0)),
        u16(9) + u32(4) + u32(1) + u16(0), record(0x0C), record(0x3C),
    ))
    libid = OFFICE_LIBID.encode("ascii")
    refs = b"".join((
        record(0x16, b"Office"), record(0x3E, "Office".encode("utf-16le")),
        record(0x0D, u32(len(libid)) + libid + u32(0) + u16(0)),
    ))
    records = [info, refs, record(0x0F, u16(len(names))), record(0x13, u16(0xFFFF))]
    for name in names:
        ascii_name = name.encode("ascii")
        unicode_name = name.encode("utf-16le")
        records.extend((
            record(0x19, ascii_name), record(0x47, unicode_name),
            record(0x1A, ascii_name), record(0x32, unicode_name),
            record(0x1C), record(0x48), record(0x31, u32(0)),
            record(0x1E, u32(0)), record(0x2C, u16(0xFFFF)),
            record(0x22 if name in classes else 0x21), record(0x2B),
        ))
    records.append(record(0x10))
    return b"".join(records)


def visibility_field(project_id, value, seed):
    """Encode the standard unlocked, password-free project metadata fields."""
    key = sum(project_id.encode("ascii")) & 255
    output = bytearray((seed, seed ^ 2, seed ^ key))
    unencrypted, previous, older = key, output[-1], output[-2]
    ignored = bytes((seed & 6) // 2)
    for byte in ignored + u32(len(value)) + value:
        encoded = byte ^ ((older + unencrypted) & 255)
        output.append(encoded)
        unencrypted, previous, older = byte, encoded, previous
    return output.hex().upper()


def build_project(modules, codepage=936, project_name=PROJECT_NAME, classes=()):
    # Keep a stable project identity across builds and Office upgrades.
    if not NAME.fullmatch(project_name):
        raise ValueError(f"Invalid VBA project name: {project_name}")
    project_urn = "urn:slidesci:mac:vba:" + project_name.casefold()
    project_id = "{" + str(uuid.uuid5(uuid.NAMESPACE_URL, project_urn)).upper() + "}"
    settings = [
        f'ID="{project_id}"', *(("Class=" if name in classes else "Module=") + name for name in modules),
        f'Name="{project_name}"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
        f'CMG="{visibility_field(project_id, bytes(4), 2)}"',
        f'DPB="{visibility_field(project_id, bytes(1), 4)}"',
        f'GC="{visibility_field(project_id, bytes([255]), 6)}"', "",
        "[Host Extender Info]", "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
        "",
    ]
    name_map = b"".join(
        name.encode("ascii") + b"\0" + (name + "\0").encode("utf-16le") for name in modules
    ) + bytes(2)
    root = {"PROJECT": "\r\n".join(settings).encode("ascii"), "PROJECTwm": name_map}
    streams = {
        "_VBA_PROJECT": struct.pack("<HHBH", 0x61CC, 0xFFFF, 0, 1),
        "dir": compressed(project_directory(modules, codepage, project_name, classes)),
    }
    for name, source in modules.items():
        try:
            encoded = source.replace("\r\n", "\n").replace("\n", "\r\n").encode(f"cp{codepage}")
        except UnicodeEncodeError as exc:
            line = source.count("\n", 0, exc.start) + 1
            raise ValueError(f"{name}.bas:{line}: {source[exc.start:exc.end]!r} is outside CP{codepage}") from exc
        streams[name] = compressed(encoded)
    return compound_file(root, streams)
