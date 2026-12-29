#!/usr/bin/env python3
"""tables-pictures.py -- the pictures of the examples of the chapter on
tables, rules and graphics, made with the standard library: the same
picture, 60 by 30 pixels, left half red, right half blue, in every format
the chapter speaks of. The JPEG alone is kept here as it is."""
import base64
import struct
import zlib

WIDTH, HEIGHT = 60, 30


def color(x):
    return (200, 0, 0) if x < WIDTH // 2 else (0, 0, 200)


def write(name, data):
    with open(name, 'wb') as f:
        f.write(data)


def chunk(kind, data):
    return struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))


def png(name, depth, kind, pixel, interlaced=False, extra=b'', dpi=None):
    """pixel(x) gives the bytes of a pixel"""
    rows = b''
    if interlaced:
        for x0, y0, dx, dy in ((0, 0, 8, 8), (4, 0, 8, 8), (0, 4, 4, 8), (2, 0, 4, 4),
                               (0, 2, 2, 4), (1, 0, 2, 2), (0, 1, 1, 2)):
            for _ in range(y0, HEIGHT, dy):
                rows += b'\0' + b''.join(pixel(x) for x in range(x0, WIDTH, dx))
    else:
        rows = (b'\0' + b''.join(pixel(x) for x in range(WIDTH))) * HEIGHT
    head = chunk(b'IHDR', struct.pack('>IIBBBBB', WIDTH, HEIGHT, depth, kind, 0, 0, interlaced))
    if dpi:
        metre = round(dpi / 0.0254)
        extra = chunk(b'pHYs', struct.pack('>IIB', metre, metre, 1)) + extra
    write(name, b'\x89PNG\r\n\x1a\n' + head + extra + chunk(b'IDAT', zlib.compress(rows)) + chunk(b'IEND', b''))


png('rgb.png', 8, 2, lambda x: bytes(color(x)))
png('dpi.png', 8, 2, lambda x: bytes(color(x)), dpi=144)
png('alpha.png', 8, 6, lambda x: bytes(color(x)) + bytes([255 if x < 40 else 64]))
png('gray.png', 8, 0, lambda x: bytes([color(x)[0]]))
png('palette.png', 8, 3, lambda x: bytes([x >= WIDTH // 2]), extra=chunk(b'PLTE', bytes((200, 0, 0, 0, 0, 200))))
png('deep.png', 16, 2, lambda x: b''.join(bytes([c, c]) for c in color(x)))
png('interlaced.png', 8, 2, lambda x: bytes(color(x)), interlaced=True)

# BMP: 24 bits a pixel, a row a multiple of four bytes
row = b''.join(bytes(reversed(color(x))) for x in range(WIDTH))
row += bytes(-len(row) % 4)
write('picture.bmp', b'BM' + struct.pack('<IHHI', 54 + len(row) * HEIGHT, 0, 0, 54)
      + struct.pack('<IiiHHIIiiII', 40, WIDTH, HEIGHT, 1, 24, 0, len(row) * HEIGHT, 3780, 3780, 0, 0) + row * HEIGHT)

# GIF: two colours, the codes of LZW without a code longer than three bits
bits, n, room = 0, 0, 0
stream = bytearray()


def code(value):
    global bits, n
    bits |= value << n
    n += 3
    while n >= 8:
        stream.append(bits & 255)
        bits >>= 8
        n -= 8


for i in range(WIDTH * HEIGHT):
    if i % 2 == 0:
        code(4)
    code(int(i % WIDTH >= WIDTH // 2))
code(5)
if n:
    stream.append(bits & 255)
blocks = b''.join(bytes([len(stream[i:i + 255])]) + bytes(stream[i:i + 255]) for i in range(0, len(stream), 255))
write('picture.gif', b'GIF89a' + struct.pack('<HHBBB', WIDTH, HEIGHT, 0x80, 0, 0) + bytes((200, 0, 0, 0, 0, 200))
      + b',' + struct.pack('<HHHHB', 0, 0, WIDTH, HEIGHT, 0) + b'\x02' + blocks + b'\0;')

# TIFF: one strip, not compressed
strip = b''.join(bytes(color(x)) for x in range(WIDTH)) * HEIGHT
entries = [(256, 3, 1, WIDTH), (257, 3, 1, HEIGHT), (258, 3, 3, 8 + 2 + 9 * 12 + 4), (259, 3, 1, 1), (262, 3, 1, 2),
           (273, 4, 1, 8 + 2 + 9 * 12 + 4 + 6), (277, 3, 1, 3), (278, 3, 1, HEIGHT), (279, 4, 1, len(strip))]
write('picture.tif', b'II*\0' + struct.pack('<IH', 8, len(entries))
      + b''.join(struct.pack('<HHI', *e[:3]) + (struct.pack('<HH', e[3], 0) if e[1] == 3 and e[2] == 1 else struct.pack('<I', e[3]))
                 for e in entries) + bytes(4) + struct.pack('<HHH', 8, 8, 8) + strip)

write('picture.svg', b'''<svg xmlns="http://www.w3.org/2000/svg" width="60" height="30">
<rect width="30" height="30" fill="#c80000"/><rect x="30" width="30" height="30" fill="#0000c8"/></svg>
''')


# PDF: two pages, the second another picture
def pdf(name, pages):
    objects = [b'<</Type/Catalog/Pages 2 0 R>>',
               b'<</Type/Pages/Count %d/Kids[%s]>>' % (len(pages), b' '.join(b'%d 0 R' % (3 + 2 * i) for i in range(len(pages))))]
    for i, (size, content) in enumerate(pages):
        objects.append(b'<</Type/Page/Parent 2 0 R/MediaBox[0 0 %d %d]/Resources<<>>/Contents %d 0 R>>' % (*size, 4 + 2 * i))
        objects.append(b'<</Length %d>>\nstream\n%s\nendstream' % (len(content), content))
    data, places = b'%PDF-1.4\n', []
    for i, o in enumerate(objects, 1):
        places.append(len(data))
        data += b'%d 0 obj\n%s\nendobj\n' % (i, o)
    start = len(data)
    data += b'xref\n0 %d\n0000000000 65535 f \n' % (len(objects) + 1) + b''.join(b'%010d 00000 n \n' % p for p in places)
    write(name, data + b'trailer\n<</Size %d/Root 1 0 R>>\nstartxref\n%d\n%%%%EOF\n' % (len(objects) + 1, start))


halves = b'0.8 0 0 rg 0 0 30 30 re f 0 0 0.8 rg 30 0 30 30 re f'
pdf('picture.pdf', [((60, 30), halves), ((200, 200), b'0 0 200 200 re f')])
write('picture.jpg', base64.b64decode(
    '/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDABQODxIPDRQSEBIXFRQYHjIhHhwcHj0sLiQySUBMS0dARkVQWnNiUFVt'
    'VkVGZIhlbXd7gYKBTmCNl4x9lnN+gXz/2wBDARUXFx4aHjshITt8U0ZTfHx8fHx8fHx8fHx8fHx8fHx8fHx8fHx8'
    'fHx8fHx8fHx8fHx8fHx8fHx8fHx8fHx8fHz/wAARCAAeADwDASIAAhEBAxEB/8QAFwABAQEBAAAAAAAAAAAAAAAA'
    'AAMEBf/EABcQAQADAAAAAAAAAAAAAAAAAAACAzP/xAAXAQEBAQEAAAAAAAAAAAAAAAAGAAME/8QAGxEBAAEFAQAA'
    'AAAAAAAAAAAAAAECAzNxsQT/2gAMAwEAAhEDEQA/AOIA4iYTvykonflJt581G46yv4qtTxkALRgASbwAwsE78pKJ'
    '35SbefNRuOsr+KrU8ZAC0YAEn//Z'))
