"""Write the MS-CFB v3 compound file containing the VBA project streams."""

import struct
from dataclasses import dataclass


FREE = 0xFFFFFFFF
END = 0xFFFFFFFE
FAT = 0xFFFFFFFD
DIFAT = 0xFFFFFFFC
SECTOR = 512
MINI_SECTOR = 64


@dataclass
class Entry:
    name: str
    kind: int
    color: int = 1
    left: int = FREE
    right: int = FREE
    child: int = FREE
    start: int = END
    size: int = 0

    def encoded(self):
        name = (self.name + "\0").encode("utf-16le") if self.name else b""
        if len(name) > 64:
            raise ValueError(f"CFB name exceeds 31 UTF-16 units: {self.name}")
        return struct.pack(
            "<64sHBBIII16sIQQIQ", name, len(name), self.kind, self.color,
            self.left, self.right, self.child, bytes(16), 0, 0, 0,
            self.start, self.size,
        )


def block_count(size, block):
    return (size + block - 1) // block


def sibling_tree(entries, indexes):
    # A median-split tree has leaf depths differing by at most one.
    # Coloring only its deepest leaves red equalizes all black heights.
    ordered = sorted(indexes, key=lambda i: (len(entries[i].name), entries[i].name.upper()))
    deepest = len(ordered).bit_length() - 1

    def link(lo, hi, depth):
        if lo >= hi:
            return FREE
        mid = (lo + hi) // 2
        index = ordered[mid]
        node = entries[index]
        node.left = link(lo, mid, depth + 1)
        node.right = link(mid + 1, hi, depth + 1)
        node.color = int(depth == 0 or depth != deepest)
        return index

    return link(0, len(ordered), 0)


def compound_file(root_streams, vba_streams):
    """Serialize a root storage, its VBA storage and their named byte streams."""
    entries = [Entry("Root Entry", 5), Entry("VBA", 1, start=0)]
    sectors = []
    fat = []
    mini = bytearray()
    mini_fat = []

    def store_regular(data, padding=b"\0"):
        if not data:
            return END
        start = len(sectors)
        count = block_count(len(data), SECTOR)
        for index in range(count):
            chunk = data[SECTOR * index:SECTOR * (index + 1)]
            sectors.append(chunk.ljust(SECTOR, padding))
            fat.append(start + index + 1 if index + 1 < count else END)
        return start

    for parent, streams in ((0, root_streams), (1, vba_streams)):
        children = [1] if parent == 0 else []
        for name, data in streams.items():
            entry = Entry(name, 2, size=len(data))
            if len(data) >= 4096:
                entry.start = store_regular(data)
            elif data:
                entry.start = len(mini_fat)
                count = block_count(len(data), MINI_SECTOR)
                mini.extend(data.ljust(count * MINI_SECTOR, b"\0"))
                mini_fat.extend(range(entry.start + 1, entry.start + count))
                mini_fat.append(END)
            children.append(len(entries))
            entries.append(entry)
        entries[parent].child = sibling_tree(entries, children)

    entries[0].size = len(mini)
    entries[0].start = store_regular(mini)
    minifat_bytes = struct.pack(f"<{len(mini_fat)}I", *mini_fat)
    minifat_start = store_regular(minifat_bytes, b"\xff")
    blank = Entry("", 0, color=0, start=0).encoded()
    directory = b"".join(entry.encoded() for entry in entries) + blank * (-len(entries) % 4)
    directory_start = store_regular(directory)

    fat_count, difat_count = 0, 0
    while True:
        new_fat = block_count(len(sectors) + difat_count + fat_count, 128)
        new_difat = block_count(max(0, new_fat - 109), 127)
        if (new_fat, new_difat) == (fat_count, difat_count):
            break
        fat_count, difat_count = new_fat, new_difat
    fat_ids = list(range(len(sectors), len(sectors) + fat_count))
    difat_start = len(sectors) + fat_count if difat_count else END
    fat.extend([FAT] * fat_count + [DIFAT] * difat_count)
    fat.extend([FREE] * (-len(fat) % 128))
    for i in range(0, len(fat), 128):
        sectors.append(struct.pack("<128I", *fat[i:i+128]))
    for index in range(difat_count):
        ids = fat_ids[109 + 127*index:109 + 127*(index+1)]
        ids.extend([FREE] * (127 - len(ids)))
        next_sector = difat_start + index + 1 if index + 1 < difat_count else END
        sectors.append(struct.pack("<128I", *ids, next_sector))
    in_header = (fat_ids + [FREE] * 109)[:109]
    header = struct.pack(
        "<8s16sHHHHH6s9I109I", bytes.fromhex("D0CF11E0A1B11AE1"), bytes(16),
        0x003E, 3, 0xFFFE, 9, 6, bytes(6), 0, fat_count, directory_start, 0,
        4096, minifat_start, block_count(len(minifat_bytes), SECTOR), difat_start,
        difat_count, *in_header,
    )
    return header + b"".join(sectors)
