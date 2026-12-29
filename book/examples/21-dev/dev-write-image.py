# Writes dev-write-image.png, 40 by 20 pixels, at 300 pixels an inch, and
# dev-write-broken.png, which is no image.
import struct
import zlib


def chunk(kind, data):
    return (struct.pack(">I", len(data)) + kind + data
            + struct.pack(">I", zlib.crc32(kind + data)))


with open("dev-write-image.png", "wb") as out:
    out.write(b"\x89PNG\r\n\x1a\n"
              + chunk(b"IHDR", struct.pack(">IIBBBBB", 40, 20, 8, 2, 0, 0, 0))
              + chunk(b"pHYs", struct.pack(">IIB", 11811, 11811, 1))
              + chunk(b"IDAT", zlib.compress((b"\0" + b"\xc0\x20\x20" * 40) * 20))
              + chunk(b"IEND", b""))
with open("dev-write-broken.png", "w") as out:
    out.write("no image\n")
