"""Pictures carry pixels only: find and strip metadata in PNG, WebP and JPEG files.

Usage: python imagemeta.py check <file or folder> ...
       python imagemeta.py strip <file or folder> ...

A picture may hold text the eye never sees: a PNG text chunk, EXIF, XMP, a provenance (C2PA) manifest naming the tool
and place that made it. Nothing published may carry any of that. check lists every picture holding anything but the
chunks needed to draw it; strip rewrites PNGs keeping only those chunks, so the pixels are unchanged byte for byte
(the image data chunks are copied as they are). verify.py runs the check over the repository and the guide.
"""
import struct
import sys
from pathlib import Path

PNG_SIG = b"\x89PNG\r\n\x1a\n"
PNG_KEEP = {b"IHDR", b"PLTE", b"IDAT", b"IEND", b"tRNS", b"gAMA", b"sRGB", b"pHYs"}   # what drawing the picture needs
WEBP_KEEP = {b"VP8 ", b"VP8L", b"VP8X", b"ALPH", b"ANIM", b"ANMF"}
JPEG_KEEP = {0xC0, 0xC1, 0xC2, 0xC3, 0xC4, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF, 0xDB, 0xDD, 0xE0, 0xEE}
SUFFIXES = {".png", ".webp", ".jpg", ".jpeg"}


def png_chunks(data):
    """[(type, whole chunk bytes)] of a PNG; ValueError when it is not one."""
    if not data.startswith(PNG_SIG):
        raise ValueError("not a PNG")
    out, i = [], len(PNG_SIG)
    while i < len(data):
        if i + 12 > len(data):
            raise ValueError("truncated PNG chunk")
        n = struct.unpack(">I", data[i:i + 4])[0]
        kind = data[i + 4:i + 8]
        out.append((kind, data[i:i + 12 + n]))
        i += 12 + n
        if kind == b"IEND":
            if data[i:].strip(b"\x00"):
                out.append((b"after IEND", data[i:]))
            break
    return out


def extras(data):
    """The names of whatever a picture holds beyond what drawing it needs (an empty list: pixels only)."""
    if data.startswith(PNG_SIG):
        return sorted({k.decode("latin-1") for k, _ in png_chunks(data) if k not in PNG_KEEP})
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        found, i = set(), 12
        while i + 8 <= len(data):
            kind, n = data[i:i + 4], struct.unpack("<I", data[i + 4:i + 8])[0]
            if kind not in WEBP_KEEP:
                found.add(kind.decode("latin-1"))
            i += 8 + n + (n & 1)
        return sorted(found)
    if data[:2] == b"\xff\xd8":
        found, i = set(), 2
        while i + 4 <= len(data) and data[i] == 0xFF:
            marker = data[i + 1]
            if marker == 0xDA:   # start of scan: image data follows to the end
                break
            n = struct.unpack(">H", data[i + 2:i + 4])[0]
            if marker not in JPEG_KEEP:
                found.add(f"marker {marker:02X}")
            elif marker == 0xE0 and not data[i + 4:i + 9].startswith(b"JFIF"):
                found.add("APP0 not JFIF")
            i += 2 + n
        return sorted(found)
    return ["not a PNG, WebP or JPEG"]


def strip_png(path):
    """Rewrite a PNG keeping only PNG_KEEP chunks. Returns the chunk types removed."""
    data = Path(path).read_bytes()
    chunks = png_chunks(data)
    gone = [k.decode("latin-1") for k, _ in chunks if k not in PNG_KEEP]
    if gone:
        Path(path).write_bytes(PNG_SIG + b"".join(c for k, c in chunks if k in PNG_KEEP))
    return gone


def pictures(paths):
    for p in map(Path, paths):
        if p.is_dir():
            yield from sorted(q for q in p.rglob("*") if q.suffix.lower() in SUFFIXES)
        else:
            yield p


if __name__ == "__main__":
    if len(sys.argv) < 3 or sys.argv[1] not in ("check", "strip"):
        raise SystemExit(__doc__)
    bad = 0
    for p in pictures(sys.argv[2:]):
        if sys.argv[1] == "strip" and p.suffix.lower() == ".png":
            gone = strip_png(p)
            if gone:
                print(f"stripped {p}: {', '.join(gone)}")
        left = extras(p.read_bytes())
        if left:
            bad += 1
            print(f"metadata {p}: {', '.join(left)}")
    raise SystemExit(1 if bad else 0)
