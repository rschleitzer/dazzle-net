#!/usr/bin/env python3
"""build.py [--check] [name ...] -- chapters from their templates:
src/<name>.xml -> chapters/<name>.xml, with every @@directive@@ replaced by
what the example files and the recorded outputs hold. The chapters are
those of the three books of the set, dazzle-net-book.xml; a chapter of the set
in another language is <language>/<name>, src/de/first.xml ->
chapters/de/first.xml, and takes from the same examples.

  @@file <dir>/<file>@@            a file of the examples, whole
  @@flines <dir>/<file> <a> <b>@@  its lines a to b
  @@exp <dir>/<file>@@             what a command gave (examples/<dir>/expected/<file>)
  @@lines <dir>/<file> <a> <b>@@   lines a to b of that
  @@wexp ...@@, @@wlines ...@@     the same two, a line longer than a page
                                   is wide continued on the next, four
                                   columns further in

All of them give text for a listing. A programlisting says its language
(language="dsssl", "sgml", "xml", "csharp", "sh") where it has one; a screen says
none. A chapter without a template is written by hand and left alone.
--check writes nothing and says which chapters are not what their
templates give (exit 1 if any). Asked of all chapters, --check then runs
the two checks beside this script: names.py (what a chapter marks up as a
name of the sources is one, a line it quotes stands in the
sources, and a program or an output it shows is taken from the examples)
and languages.py (a set in another language is the English one chapter by
chapter); what they say is shown, and a failure of theirs is one of this.

The books are set with a copy of the outfit for DocBook in their
directory, docbook/, which is not in the repository: docbook/outfit.py of
a dazy checkout lays it (python3 <dazy>/docbook/outfit.py book/docbook).
Neither this script nor its checks need it, or an engine.

Only the standard library."""
import glob
import os
import re
import subprocess
import sys

S = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EX = os.path.join(S, 'examples')
OUT = os.path.join(S, 'chapters')
WIDE = 78


def esc(t):
    return t.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def read(*path):
    with open(os.path.join(EX, *path), encoding='utf-8') as f:
        return f.read()


def folded(text):
    """Lines no longer than a page is wide: a longer one is divided at a
    space and goes on four columns further in than it began."""
    out = []
    for line in text.split('\n'):
        indent = ' ' * (len(line) - len(line.lstrip(' ')) + 4)
        first = True
        while len(line) > WIDE:
            at = line.rfind(' ', len(indent) if not first else 0, WIDE + 1)
            if at <= (len(indent) if not first else len(line) - len(line.lstrip(' '))):
                at = WIDE
            out.append(line[:at].rstrip())
            line = indent + line[at:].lstrip(' ')
            first = False
        out.append(line)
    return '\n'.join(out)


def directive(m):
    kind, arg = m.group(1), m.group(2).strip()
    if kind in ('wexp', 'wlines'):
        d, f = arg.split(' ')[0].split('/', 1)
        lines = read(d, 'expected', f).rstrip('\n').split('\n')
        if kind == 'wlines':
            _, a, b = arg.split(' ')
            lines = lines[int(a) - 1:int(b)]
        return esc(folded('\n'.join(lines)))
    if kind == 'file':
        return esc(read(arg).rstrip('\n'))
    if kind == 'flines':
        path, a, b = arg.split(' ')
        return esc('\n'.join(read(path).rstrip('\n').split('\n')[int(a) - 1:int(b)]))
    if kind == 'exp':
        d, f = arg.split('/', 1)
        return esc(read(d, 'expected', f).rstrip('\n'))
    if kind == 'lines':
        path, a, b = arg.split(' ')
        d, f = path.split('/', 1)
        return esc('\n'.join(read(d, 'expected', f).rstrip('\n').split('\n')[int(a) - 1:int(b)]))
    raise SystemExit('unknown directive ' + kind)


def main():
    args = sys.argv[1:]
    check = '--check' in args
    given = [a for a in args if a != '--check']
    # (the templates of the English chapters, then those of each other language)
    names = given or ([os.path.basename(p)[:-4] for p in sorted(glob.glob(S + '/src/*.xml'))]
                      + [os.path.relpath(p, S + '/src')[:-4].replace(os.sep, '/')
                         for p in sorted(glob.glob(S + '/src/*/*.xml'))])
    other = 0
    for name in names:
        with open(f'{S}/src/{name}.xml', encoding='utf-8') as f:
            t = re.sub(r'@@(\w+) ([^@]+)@@', directive, f.read())
        if check:
            try:
                with open(f'{OUT}/{name}.xml', encoding='utf-8') as f:
                    same = f.read() == t
            except OSError:
                same = False
            print(name, 'as its template gives it' if same else 'IS NOT what its template gives')
            other += not same
            continue
        os.makedirs(os.path.dirname(f'{OUT}/{name}.xml'), exist_ok=True)
        with open(f'{OUT}/{name}.xml', 'w', encoding='utf-8') as f:
            f.write(t)
        print(name, len(re.sub(r'<[^>]+>', ' ', t).split()), 'words')
    if check and not given:
        for script in ('names.py', 'languages.py'):
            held = subprocess.run([sys.executable, '-I', os.path.join(S, 'tools', script)],
                                  capture_output=True, text=True)
            print((held.stdout + held.stderr).rstrip('\n'))
            other += held.returncode != 0
    if check and other:
        raise SystemExit(1)


if __name__ == '__main__':
    main()
