#!/usr/bin/env python3
"""pdfcheck.py [--brief] <file.pdf> ... -- a PDF that dazzle wrote, read
again: what is in it, and where on the page.

The examples of the books are held by what this says
(book/examples/run.sh): the bytes of a PDF hold its date and a number of
its own and are another each time, the facts are not. It reads what
PDFsharp writes -- objects in the file or in object streams, a stream as
it is or deflated -- with nothing but the standard library. Said, a line
each:

  pages 2
  title "..."                      where the document has one
  font Arial-BoldMT                each font by its name in the file,
                                   without the six letters of a subset;
                                   "not embedded" where it is not
  page labels from page 1: i, beginning at 1
                                   the style as a page number of it is
                                   written: 1, i, I, a, A
  page 1: 595.3 x 841.9            the size in points; behind it, in the
                                   order they are drawn:
    text 72.0-101.4 y 81.1 ArialMT 10: "Hello"
                                   from x to x on the baseline y: a line
                                   of text, or the part of it in one font,
                                   size and colour; a gap wider than the
                                   size of the type begins another, a
                                   smaller one is read as a blank -- so
                                   letters that are set apart
                                   (letter-spacing) stand here with
                                   blanks between them
    line 72.0 100.0 - 300.0 100.0 width 0.5
                                   from x y to x y; a dash behind it
    rect 72.0 100.0 200.0 x 14.0   x y of the upper left corner, width
                                   and height, filled
    image 72.0 100.0 200.0 x 50.0 (400 x 100 pixels)
    link 72.0 71.2 30.0 x 11.5 opens https://example.org/

Lengths are points, rounded to a tenth, and a place is counted from the
UPPER left corner of the page. A colour that is not black stands behind
the size or the place, #c00000. "slanted" and "stroked" behind the name
of a font: its letters are inclined, or made bold by a line around them,
because the font has no such face.

--brief: pages, title, fonts, labels, sizes and links alone.

Status 1 where a file is not read, with the reason; 2 asked wrongly."""
import re
import sys
import zlib


class Wrong(Exception):
    pass


class Name(str):
    pass


class Ref(int):
    pass


class Op(str):
    pass


SPACE = b' \t\r\n\f\0'
DELIM = b'()<>[]{}/%'
ESCAPES = {110: 10, 114: 13, 116: 9, 98: 8, 102: 12}


class Reader:
    """The objects of a stretch of bytes, one after the other: a number, a
    Name, a string (bytes), a list, a dict, a Ref; any other word an Op."""

    def __init__(self, data, at=0):
        self.d, self.p = data, at

    def blank(self):
        d = self.d
        while self.p < len(d):
            if d[self.p] in SPACE:
                self.p += 1
            elif d[self.p] == 37:
                while self.p < len(d) and d[self.p] not in b'\r\n':
                    self.p += 1
            else:
                return

    def next(self):
        """The next object, or None at the end."""
        self.blank()
        d, p = self.d, self.p
        if p >= len(d):
            return None
        c = d[p:p + 1]
        if c == b'/':
            self.p += 1
            word = self.word()
            return Name(re.sub(rb'#([0-9A-Fa-f]{2})', lambda m: bytes([int(m.group(1), 16)]), word).decode('latin-1'))
        if c == b'(':
            return self.literal()
        if d[p:p + 2] == b'<<':
            self.p += 2
            out, items = {}, self.until('>>')
            for k in range(0, len(items) - 1, 2):
                out[str(items[k])] = items[k + 1]
            return out
        if c == b'<':
            end = d.index(b'>', p)
            self.p = end + 1
            digits = re.sub(rb'\s', b'', d[p + 1:end]).decode()
            return bytes.fromhex(digits + '0' * (len(digits) % 2))
        if c == b'[':
            self.p += 1
            return self.until(']')
        if d[p:p + 2] == b'>>':
            self.p += 2
            return Op('>>')
        if c in (b']', b'{', b'}', b')', b'>'):
            self.p += 1
            return Op(c.decode())
        word = self.word()
        if re.fullmatch(rb'[+-]?\d+', word):
            m = re.compile(rb'\s+(\d+)\s+R(?![A-Za-z0-9])').match(d, self.p)
            if m:
                self.p = m.end()
                return Ref(word)
            return int(word)
        if re.fullmatch(rb'[+-]?(\d+\.\d*|\.\d+)', word):
            return float(word)
        return {b'true': True, b'false': False}.get(word, Op(word.decode('latin-1')))

    def word(self):
        p = self.p
        while self.p < len(self.d) and self.d[self.p] not in SPACE and self.d[self.p] not in DELIM:
            self.p += 1
        return self.d[p:self.p]

    def until(self, end):
        out = []
        while True:
            x = self.next()
            if x is None:
                raise Wrong('an object does not end')
            if isinstance(x, Op) and x == end:
                return out
            out.append(x)

    def literal(self):
        d, out, depth = self.d, bytearray(), 1
        self.p += 1
        while True:
            c = d[self.p]
            self.p += 1
            if c == 92:
                c = d[self.p]
                self.p += 1
                if c in b'01234567':
                    m = re.compile(rb'[0-7]{1,3}').match(d, self.p - 1)
                    self.p = m.end()
                    out.append(int(m.group(), 8) & 255)
                elif c == 13:
                    self.p += d[self.p:self.p + 1] == b'\n'
                elif c != 10:
                    out.append(ESCAPES.get(c, c))
                continue
            depth += (c == 40) - (c == 41)
            if not depth:
                return bytes(out)
            out.append(c)


class File:
    def __init__(self, data):
        if data[:5] != b'%PDF-':
            raise Wrong('does not begin as a PDF')
        self.at = {}
        self.known = {}
        self.data = data
        self.trailer = {}
        at = re.search(rb'startxref\s+(\d+)\s+%%EOF\s*$', data)
        if not at:
            raise Wrong('does not end with startxref, a number and %%EOF')
        at, seen = int(at.group(1)), set()
        while at is not None and at not in seen:
            seen.add(at)
            at = self.table(at)
        if 'Root' not in self.trailer:
            raise Wrong('the trailer names no /Root')

    def table(self, at):
        r = Reader(self.data, at)
        if self.data[at:at + 4] == b'xref':
            r.p += 4
            while True:
                first = r.next()
                if isinstance(first, Op):
                    break
                for n in range(first, first + r.next()):
                    place, _, kind = r.next(), r.next(), r.next()
                    if kind == 'n':
                        self.at.setdefault(n, place)
            trailer = r.next()
        else:
            trailer, rows = self.object_at(at)
            w = trailer['W']
            index = trailer.get('Index', [0, trailer['Size']])
            p = 0
            for k in range(0, len(index), 2):
                for n in range(index[k], index[k] + index[k + 1]):
                    v = []
                    for width in w:
                        v.append(int.from_bytes(rows[p:p + width], 'big'))
                        p += width
                    if not w[0] or v[0] == 1:
                        self.at.setdefault(n, v[1])
                    elif v[0] == 2:
                        self.at.setdefault(n, (v[1], v[2]))
        for k, v in trailer.items():
            self.trailer.setdefault(k, v)
        return trailer.get('Prev')

    def object_at(self, at):
        """(the object that begins there, the bytes of its stream or None)"""
        m = re.compile(rb'\s*\d+\s+\d+\s+obj').match(self.data, at)
        if not m:
            raise Wrong('no object begins at %d, where the table says one does' % at)
        r = Reader(self.data, m.end())
        value = r.next()
        r.blank()
        if self.data[r.p:r.p + 6] != b'stream':
            return value, None
        p = r.p + 6
        p += 2 if self.data[p:p + 2] == b'\r\n' else 1
        raw = self.data[p:p + self.get(value['Length'])]
        filters = self.get(value.get('Filter', []))
        for f in filters if isinstance(filters, list) else [filters]:
            if f != 'FlateDecode':
                return value, raw
            # (PDFsharp leaves the sum behind a deflated stream out)
            raw = zlib.decompressobj().decompress(raw)
            parms = self.get(value.get('DecodeParms', {}))
            if isinstance(parms, dict) and parms.get('Predictor', 1) >= 10:
                raw = unpredicted(raw, parms.get('Columns', 1) * parms.get('Colors', 1) * parms.get('BitsPerComponent', 8) // 8)
        return value, raw

    def whole(self, x):
        if not isinstance(x, Ref):
            return x, None
        if x not in self.known:
            at = self.at.get(int(x))
            if at is None:
                raise Wrong('object %d is named and is not there' % x)
            if isinstance(at, tuple):
                head, body = self.whole(Ref(at[0]))
                r = Reader(body)
                places = [(r.next(), r.next()) for _ in range(head['N'])]
                self.known[x] = (Reader(body, head['First'] + places[at[1]][1]).next(), None)
            else:
                self.known[x] = self.object_at(at)
        return self.known[x]

    def get(self, x):
        return self.whole(x)[0]

    def stream(self, x):
        return self.whole(x)[1] or b''


def unpredicted(raw, width):
    out, before = bytearray(), bytes(width)
    for p in range(0, len(raw), width + 1):
        kind, row = raw[p], bytearray(raw[p + 1:p + 1 + width])
        if kind == 2:
            for k in range(len(row)):
                row[k] = (row[k] + before[k]) & 255
        elif kind:
            raise Wrong('a table packed in a way this does not read (%d)' % kind)
        out += row
        before = bytes(row)
    return bytes(out)


def utf16(b):
    return b.decode('utf-16-be', 'replace')


def string(b):
    if b[:2] == b'\xfe\xff':
        return utf16(b[2:])
    if b[:2] == b'\xff\xfe':
        return b[2:].decode('utf-16-le', 'replace')
    return b.decode('latin-1')


class Font:
    def __init__(self, file, x):
        d = file.get(x)
        self.name = re.sub(r'^[A-Z]{6}\+', '', d.get('BaseFont', '?'))
        self.wide = d.get('Subtype') == 'Type0'
        self.widths, self.default = {}, 0
        carrier = d
        if self.wide:
            carrier = file.get(file.get(d['DescendantFonts'])[0])
            self.default = file.get(carrier.get('DW', 1000))
            w, k = file.get(carrier.get('W', [])), 0
            while k < len(w):
                then = file.get(w[k + 1])
                if isinstance(then, list):
                    for n, width in enumerate(then):
                        self.widths[w[k] + n] = file.get(width)
                    k += 2
                else:
                    for n in range(w[k], then + 1):
                        self.widths[n] = file.get(w[k + 2])
                    k += 3
        else:
            for n, width in enumerate(file.get(d.get('Widths', []))):
                self.widths[file.get(d.get('FirstChar', 0)) + n] = file.get(width)
        about = file.get(carrier.get('FontDescriptor', {}))
        self.embedded = any(k in about for k in ('FontFile', 'FontFile2', 'FontFile3'))
        self.text = {}
        if 'ToUnicode' in d:
            r, held = Reader(file.stream(d['ToUnicode'])), []
            while True:
                x = r.next()
                if x is None:
                    break
                if not isinstance(x, Op):
                    held.append(x)
                    continue
                if x == 'endbfchar':
                    for k in range(0, len(held) - 1, 2):
                        self.text[int.from_bytes(held[k], 'big')] = utf16(held[k + 1])
                elif x == 'endbfrange':
                    for k in range(0, len(held) - 2, 3):
                        a, b = (int.from_bytes(h, 'big') for h in held[k:k + 2])
                        to = held[k + 2]
                        for n in range(a, b + 1):
                            self.text[n] = utf16(to[n - a]) if isinstance(to, list) else utf16(
                                (int.from_bytes(to, 'big') + n - a).to_bytes(len(to), 'big'))
                held = []

    def read(self, b):
        """[(character, its width in thousandths, is it the one-byte blank)]"""
        if self.wide:
            codes = [int.from_bytes(b[k:k + 2], 'big') for k in range(0, len(b), 2)]
        else:
            codes = list(b)
        return [(self.text.get(c, '\ufffd' if self.wide else bytes([c]).decode('cp1252', 'replace')),
                 self.widths.get(c, self.default), not self.wide and c == 32) for c in codes]


def times(m, n):
    return (m[0] * n[0] + m[1] * n[2], m[0] * n[1] + m[1] * n[3],
            m[2] * n[0] + m[3] * n[2], m[2] * n[1] + m[3] * n[3],
            m[4] * n[0] + m[5] * n[2] + n[4], m[4] * n[1] + m[5] * n[3] + n[5])


def at(m, x, y):
    return m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]


def pt(x):
    s = '%.1f' % (round(x * 1000) / 1000)
    return '0.0' if s == '-0.0' else s


def colour(v):
    """Behind a size or a place: nothing for black."""
    if len(v) == 1:
        v = [v[0]] * 3
    if len(v) == 4:
        if v == [0, 0, 0, 1]:
            return ''
        return ' cmyk(%s)' % ' '.join('%g' % round(x, 3) for x in v)
    s = '#%02x%02x%02x' % tuple(round(x * 255) for x in v)
    return '' if s == '#000000' else ' ' + s


ONE = (1, 0, 0, 1, 0, 0)


class Page:
    """What the content of a page draws, as lines of facts."""

    def __init__(self, file, page, inherited):
        self.file = file
        box = [file.get(x) for x in file.get(page.get('MediaBox', inherited.get('MediaBox')))]
        self.left, self.top = box[0], box[3]
        self.width, self.height = box[2] - box[0], box[3] - box[1]
        self.drawn = []             # ('text', {...}) or a line of facts
        self.fonts = {}
        content = page.get('Contents', [])
        told = file.get(content)
        parts = told if isinstance(told, list) else [content]
        data = b'\n'.join(file.stream(c) for c in parts)
        self.draw(data, file.get(page.get('Resources', inherited.get('Resources', {}))), ONE)

    def place(self, m, x, y):
        x, y = at(m, x, y)
        return x - self.left, self.top - y

    def draw(self, data, resources, ctm):
        file = self.file
        get = lambda kind, name: file.get(resources.get(kind, {}))[name]
        s = dict(ctm=ctm, fill=[0], stroke=[0], width=1, dash=[], phase=0, font=None, size=0,
                 tc=0, tw=0, tz=1, tl=0, rise=0, mode=0)
        kept, args, path, tm, lm = [], [], [], ONE, ONE
        r = Reader(data)
        while True:
            x = r.next()
            if x is None:
                return
            if not isinstance(x, Op):
                args.append(x)
                continue
            a, args = args, []
            if x == 'q':
                kept.append(dict(s))
            elif x == 'Q':
                s = kept.pop()
            elif x == 'cm':
                s['ctm'] = times(a, s['ctm'])
            elif x == 'w':
                s['width'] = a[0]
            elif x == 'd':
                s['dash'], s['phase'] = a
            elif x in ('g', 'rg', 'k', 'sc', 'scn'):
                s['fill'] = a
            elif x in ('G', 'RG', 'K', 'SC', 'SCN'):
                s['stroke'] = a
            elif x == 'm':
                path.append([at(s['ctm'], *a)])
            elif x == 'l':
                path[-1].append(at(s['ctm'], *a))
            elif x in ('c', 'v', 'y'):
                path[-1] += [None, at(s['ctm'], *a[-2:])]
            elif x == 'h':
                if path:
                    path[-1].append(path[-1][0])
            elif x == 're':
                x0, y0, w, h = a
                path.append([at(s['ctm'], *p) for p in ((x0, y0), (x0 + w, y0), (x0 + w, y0 + h), (x0, y0 + h), (x0, y0))])
            elif x in ('S', 's', 'f', 'F', 'f*', 'B', 'B*', 'b', 'b*', 'n'):
                if x != 'n':
                    self.painted(path, s, x)
                path = []
            elif x == 'BT':
                tm = lm = ONE
            elif x == 'Tf':
                name = a[0]
                font = get('Font', name)
                key = int(font) if isinstance(font, Ref) else name
                if key not in self.fonts:
                    self.fonts[key] = Font(file, font)
                s['font'], s['size'] = self.fonts[key], a[1]
            elif x == 'Tc':
                s['tc'] = a[0]
            elif x == 'Tw':
                s['tw'] = a[0]
            elif x == 'Tz':
                s['tz'] = a[0] / 100
            elif x == 'TL':
                s['tl'] = a[0]
            elif x == 'Ts':
                s['rise'] = a[0]
            elif x == 'Tr':
                s['mode'] = a[0]
            elif x in ('Td', 'TD'):
                if x == 'TD':
                    s['tl'] = -a[1]
                tm = lm = times((1, 0, 0, 1, a[0], a[1]), lm)
            elif x == 'Tm':
                tm = lm = tuple(a)
            elif x == 'T*':
                tm = lm = times((1, 0, 0, 1, 0, -s['tl']), lm)
            elif x in ('Tj', 'TJ', "'", '"'):
                if x == '"':
                    s['tw'], s['tc'] = a[:2]
                if x in ("'", '"'):
                    tm = lm = times((1, 0, 0, 1, 0, -s['tl']), lm)
                tm = self.shown(a[-1] if x == 'TJ' else [a[-1]], s, tm)
            elif x == 'Do':
                form = get('XObject', a[0])
                about, body = file.whole(form)
                if about.get('Subtype') == 'Form':
                    inner = times(tuple(file.get(about.get('Matrix', list(ONE)))), s['ctm'])
                    self.draw(body, file.get(about.get('Resources', resources)), inner)
                else:
                    x0, y0 = self.place(s['ctm'], 0, 0)
                    x1, y1 = self.place(s['ctm'], 1, 1)
                    self.drawn.append('image %s %s %s x %s (%d x %d pixels)' % (
                        pt(min(x0, x1)), pt(min(y0, y1)), pt(abs(x1 - x0)), pt(abs(y1 - y0)),
                        file.get(about['Width']), file.get(about['Height'])))

    def painted(self, path, s, how):
        scale = abs(s['ctm'][0] * s['ctm'][3] - s['ctm'][1] * s['ctm'][2]) ** 0.5
        for p in path:
            if None not in p and len(p) == 1:
                continue
            corners = [(x - self.left, self.top - y) for x, y in (q for q in p if q)]
            xs, ys = [c[0] for c in corners], [c[1] for c in corners]
            box = '%s %s %s x %s' % (pt(min(xs)), pt(min(ys)), pt(max(xs) - min(xs)), pt(max(ys) - min(ys)))
            square = None not in p and len(corners) in (4, 5) and all(
                abs(a[0] - b[0]) < 0.001 or abs(a[1] - b[1]) < 0.001 for a, b in zip(corners, corners[1:]))
            shape = 'rect ' if square and len(corners) > 2 else 'shape '
            if how not in ('S', 's'):
                self.drawn.append(shape + box + colour(s['fill']))
            if how not in ('f', 'F', 'f*'):
                pen = 'width %s' % ('%.3f' % (s['width'] * scale)).rstrip('0').rstrip('.')
                if s['dash']:
                    pen += ' dash ' + ' '.join('%g' % round(d * scale, 2) for d in s['dash'])
                    if s['phase']:
                        pen += ' from %g' % round(s['phase'] * scale, 2)
                pen += colour(s['stroke'])
                if None in p or len(corners) > 3 and square:
                    self.drawn.append('outline %s %s' % (box, pen))
                else:
                    for a, b in zip(corners, corners[1:]):
                        self.drawn.append('line %s %s - %s %s %s' % (pt(a[0]), pt(a[1]), pt(b[0]), pt(b[1]), pen))

    def shown(self, parts, s, tm):
        font, size = s['font'], s['size']
        m = times(tm, s['ctm'])
        text, moved = '', 0
        for part in parts:
            if not isinstance(part, bytes):
                moved -= part / 1000 * size * s['tz']
                continue
            for c, width, blank in font.read(part):
                text += c
                moved += (width / 1000 * size + s['tc'] + (s['tw'] if blank else 0)) * s['tz']
        x0, y0 = self.place(m, 0, s['rise'])
        x1, y1 = self.place(m, moved, s['rise'])
        high = size * (m[2] ** 2 + m[3] ** 2) ** 0.5
        how = ''
        if abs(m[2]) > 0.001 and abs(m[1]) < 0.001:
            how += ' slanted'
            high = size * abs(m[3])
        if s['mode'] in (1, 2):
            how += ' stroked'
        elif s['mode'] == 3:
            how += ' invisible'
        turned = ' turned to %s %s' % (pt(x1), pt(y1)) if abs(y1 - y0) > 0.01 else ''
        run = dict(x=x0, end=x1, y=y0, turned=turned, high=high, text=text,
                   face='%s%s %s%s' % (font.name, how, ('%.2f' % high).rstrip('0').rstrip('.'), colour(s['fill'])))
        last = self.drawn[-1][1] if self.drawn and isinstance(self.drawn[-1], tuple) else None
        if (last and last['face'] == run['face'] and abs(last['y'] - y0) < 0.01 and not turned and not last['turned']
                and -0.5 < x0 - last['end'] < high):
            if x0 - last['end'] > 0.15 * high and not last['text'].endswith(' ') and not text.startswith(' '):
                last['text'] += ' '
            last['text'] += text
            last['end'] = x1
        else:
            self.drawn.append(('text', run))
        return times((1, 0, 0, 1, moved, 0), tm)


def quoted(text):
    return '"%s"' % ''.join(c if c == ' ' or c.isprintable() else '\\u%04x' % ord(c) for c in text)


STYLES = {'D': '1', 'r': 'i', 'R': 'I', 'a': 'a', 'A': 'A'}


def pages_of(file, node, inherited, out):
    node = file.get(node)
    inherited = dict(inherited, **{k: node[k] for k in ('MediaBox', 'Resources') if k in node})
    if node.get('Type') == 'Pages':
        before = len(out)
        for kid in file.get(node['Kids']):
            pages_of(file, kid, inherited, out)
        if file.get(node['Count']) != len(out) - before:
            raise Wrong('the page tree counts %s pages and has %d' % (node['Count'], len(out) - before))
    else:
        out.append((node, inherited))


def facts(data, brief):
    file = File(data)
    root = file.get(file.trailer['Root'])
    found = []
    pages_of(file, root['Pages'], {}, found)
    out = ['pages %d' % len(found)]
    title = file.get(file.get(file.trailer.get('Info', {})).get('Title', b''))
    if title:
        out.append('title ' + quoted(string(title)))
    pages = [Page(file, page, inherited) for page, inherited in found]
    fonts = {}
    for p in pages:
        for f in p.fonts.values():
            fonts[f.name] = fonts.get(f.name, True) and f.embedded
    for name in sorted(fonts):
        out.append('font %s%s' % (name, '' if fonts[name] else ', not embedded'))
    nums = file.get(file.get(root.get('PageLabels', {})).get('Nums', []))
    for k in range(0, len(nums), 2):
        label = file.get(nums[k + 1])
        out.append('page labels from page %d: %s%s, beginning at %d' % (
            nums[k] + 1, STYLES.get(label.get('S'), 'no number'),
            ' behind ' + quoted(string(label['P'])) if 'P' in label else '', label.get('St', 1)))
    for n, ((page, _), p) in enumerate(zip(found, pages)):
        out.append('page %d: %s x %s' % (n + 1, pt(p.width), pt(p.height)))
        if not brief:
            for d in p.drawn:
                if isinstance(d, tuple):
                    t = d[1]
                    d = 'text %s-%s y %s %s%s: %s' % (pt(t['x']), pt(t['end']), pt(t['y']), t['face'], t['turned'], quoted(t['text']))
                out.append('  ' + d)
        for note in file.get(page.get('Annots', [])):
            note = file.get(note)
            if note.get('Subtype') != 'Link':
                continue
            x0, y0, x1, y1 = [file.get(v) for v in file.get(note['Rect'])]
            action = file.get(note.get('A', {}))
            to = 'opens ' + string(file.get(action['URI'])) if 'URI' in action else 'goes to a place of the document'
            out.append('  link %s %s %s x %s %s' % (
                pt(min(x0, x1) - p.left), pt(p.top - max(y0, y1)), pt(abs(x1 - x0)), pt(abs(y1 - y0)), to))
    return out


def main():
    args = sys.argv[1:]
    brief = '--brief' in args
    args = [a for a in args if a != '--brief']
    if not args or any(a.startswith('-') for a in args):
        sys.stderr.write(__doc__ + '\n')
        return 2
    sys.stdout.reconfigure(encoding='utf-8')
    status = 0
    for path in args:
        try:
            with open(path, 'rb') as f:
                said = facts(f.read(), brief)
        except OSError as error:
            said, status = ['pdfcheck: %s: is not read: %s' % (path, error.strerror)], 1
        except (Wrong, KeyError, IndexError, ValueError, TypeError, zlib.error) as wrong:
            said, status = ['pdfcheck: %s: %s' % (path, wrong if isinstance(wrong, Wrong) else 'is not read: %r' % wrong)], 1
        if len(args) > 1:
            print(path + ':')
        for line in said:
            print(line)
    return status


if __name__ == '__main__':
    sys.exit(main())
