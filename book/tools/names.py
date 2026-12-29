#!/usr/bin/env python3
"""names.py [file ...] -- the books held against the sources they are
about: what a chapter marks up as a name of the repository must be one,
a line it quotes must stand in them, and a program or an
output it shows must be taken from the examples that are run again.

Without a file: every chapters/*.xml of the books this script lies in, and
every chapters/<language>/*.xml of a set in another language: what is said
of a chapter here is said of it in either.
A chapter names things of the code by elements, and each is held to what
it says:

  <filename>src/cli/Program.cs</filename>
        a file of the repository, by its path from the root: it is there.
        A directory has a slash at its end (<filename>src/pdf/sgml/</filename>)
        and is one; a pattern (src/pdf/sgml/*.dtd) matches a file. What
        a program makes and what lies outside the repository says so,
        <filename role="made">hello.pdf</filename>, and is not looked
        for; a name with a <replaceable> in it is no path and is not
        either.
  <function>, <methodname>, <property>, <classname>, <constant>
        a name of the sources, written as the source writes it, a method
        with its class before a dot where that helps
        (<methodname>PdfRenderer.Render</methodname>): every part between
        the dots occurs as a word in the sources -- in src, .github,
        docs, README.md, Dazzle.sln, .gitignore, book/tools, book/style
        and book/examples. Parentheses behind a name, or type arguments, with
        what is in them, are not part of it. A name of the engine's or of
        PDFsharp's, and one of DSSSL, is no name of these sources: it is
        a <code> or a <literal>.
  <envar>DAZZLE_NET_BIN</envar>
        an environment variable: it occurs as a word in those sources.
        A variable another program reads says whose it is,
        <envar role="engine">SP_ENCODING</envar>, and is not looked for.
  <programlisting language="csharp" role="source">
        lines quoted from the sources, in any language: every line of it
        is a line of a file of src or .github, blanks at its ends aside.
  <programlisting language="csharp">, "dsssl", "scheme"; <screen>
        a program or a stylesheet, or a part of one, and what a command
        printed: in the chapter's template (src/<name>.xml, and of
        another language src/<language>/<name>.xml) the listing is a
        directive of build.py, @@file ...@@ and its kin, so what the book
        shows is a file of book/examples that run.sh runs, and what that
        gave. A chapter without a template has none of them.
  <programlisting language="sh">
        a listing says its language, and it is one the stylesheets of
        the outfit know (book/docbook/dsssl/html-code.dsl, where the
        copy is laid): else it has no colours on the pages of HTML. A
        <screen> says none.
  <chapter xml:id="dev-books">, <section xml:id="dev-books-ids">
        a chapter has the ID its file is named after, and every section
        of it an ID that begins with the chapter's: the pages of HTML and
        the places in them are named after the IDs, and an element
        without one is named after its place, which moves when a section
        comes in before it.

What fails is said a line each, with its file and its line, and the
status is 1; else one line says how much was held. A name that is right
and is refused -- a word of another program, a file of another
repository -- is marked up as what it is: role="made" for a file, <code>
or <literal> for a word that is no name of these sources.

Only the standard library."""
import glob
import os
import re
import sys

BOOK = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.dirname(BOOK)
SOURCES = ['src', '.github', 'docs', 'book/tools', 'book/style', 'book/examples',
           'README.md', 'Dazzle.sln', '.gitignore']
# (where a line that is quoted stands)
QUOTED = ['src', '.github']
# (a listing in one of these is a file of the examples, or quoted)
PROGRAMS = ('csharp', 'dsssl', 'scheme')
# (what is a text of the sources: not a picture, a font, a PDF)
TEXTS = ('.cs', '.csproj', '.sln', '.yml', '.dsl', '.dtd', '.dcl', '.xml', '.sgml', '.sh', '.py',
         '.md', '.out', '.txt', '.cmd', '')
# (what a build in the tree leaves)
BUILT = ('bin', 'obj')
NAMES = ('function', 'methodname', 'property', 'classname', 'constant')


def sources():
    """The text of the sources, and the words in it."""
    texts = []
    for start in SOURCES:
        path = os.path.join(ROOT, start)
        if os.path.isfile(path):
            files = [path]
        else:
            files = []
            for directory, directories, names in os.walk(path):
                directories[:] = [d for d in directories if not d.startswith('.') and d not in BUILT]
                files += [os.path.join(directory, name) for name in names]
        for file in sorted(files):
            if os.path.splitext(file)[1] not in TEXTS or os.path.getsize(file) > 4 << 20:
                continue
            # (the chapters are not the sources they are held against)
            if os.path.abspath(file).startswith(os.path.join(BOOK, 'chapters')):
                continue
            try:
                with open(file, encoding='utf-8') as f:
                    texts.append(f.read())
            except (OSError, UnicodeDecodeError):
                pass
    text = '\n'.join(texts)
    words = set(re.findall(r'#?[A-Za-z_$][A-Za-z0-9_$]*', text))
    words |= {word[1:] for word in words if word.startswith('#')}
    # (a name of a stylesheet or of a shell: letters with hyphens, signs around it)
    words |= set(re.findall(r'[%$]?[A-Za-z][A-Za-z0-9]*(?:-[A-Za-z0-9]+)+[%$?!]*', text))
    words |= set(re.findall(r'[%$][A-Za-z][A-Za-z0-9-]*[%$]', text))
    return text, words


def declarations():
    """The lines of src and .github, blanks at their ends aside."""
    lines = set()
    for start in QUOTED:
        for directory, directories, names in os.walk(os.path.join(ROOT, start)):
            directories[:] = [d for d in directories if d not in BUILT]
            for name in names:
                if os.path.splitext(name)[1] in TEXTS:
                    with open(os.path.join(directory, name), encoding='utf-8-sig') as f:
                        lines |= {line.strip() for line in f.read().split('\n')}
    return lines


def languages():
    """The names of the languages the stylesheets colour a listing of."""
    try:
        with open(os.path.join(BOOK, 'docbook', 'dsssl', 'html-code.dsl'), encoding='utf-8') as f:
            sheet = f.read()
    except OSError:
        return None
    at = sheet.find('(define %html-code-languages%')
    if at < 0:
        return None
    end = sheet.find('\n(define ', at + 1)
    table = sheet[at:end if end > 0 else len(sheet)]
    names = set()
    for found in re.finditer(r"\(list '\(((?:\"[^\"]+\"\s*)+)\)", table):
        names |= set(re.findall(r'"([^"]+)"', found.group(1)))
    return names


def plain(inner):
    text = re.sub(r'<[^>]+>', '', inner)
    for entity, character in (('&lt;', '<'), ('&gt;', '>'), ('&quot;', '"'), ('&apos;', "'"), ('&amp;', '&')):
        text = text.replace(entity, character)
    return ' '.join(text.split())


def plain_lines(inner):
    """The lines of a listing that say something, blanks at their ends aside."""
    text = re.sub(r'<[^>]+>', '', inner)
    for entity, character in (('&lt;', '<'), ('&gt;', '>'), ('&quot;', '"'), ('&apos;', "'"), ('&amp;', '&')):
        text = text.replace(entity, character)
    return [line.strip() for line in text.split('\n') if line.strip()]


def attribute(name, attributes):
    found = re.search(r'(?:^|\s)%s\s*=\s*(?:"([^"]*)"|\'([^\']*)\')' % re.escape(name), attributes)
    return None if not found else found.group(1) if found.group(1) is not None else found.group(2)


def main():
    given = sys.argv[1:]
    if any(a.startswith('-') for a in given):
        sys.stderr.write(__doc__)
        return 2
    files = given or (sorted(glob.glob(os.path.join(BOOK, 'chapters', '*.xml')))
                      + sorted(glob.glob(os.path.join(BOOK, 'chapters', '*', '*.xml'))))
    text, words = sources()
    known = languages()
    declared = declarations()
    failed = []
    held = {'files': 0, 'names': 0, 'variables': 0, 'listings': 0, 'sections': 0, 'declarations': 0, 'shown': 0}

    def is_word(part):
        if part in words:
            return True
        return re.search(r'(?<![\w$#%%-])%s(?![\w$-])' % re.escape(part), text) is not None

    for path in files:
        shown = os.path.relpath(path, ROOT) if os.path.abspath(path).startswith(ROOT + os.sep) else path
        try:
            with open(path, encoding='utf-8') as f:
                chapter = f.read()
        except (OSError, UnicodeDecodeError) as error:
            failed.append('%s: is not read: %s' % (shown, error))
            continue
        # (a comment is no text of the chapter; its lines stay, for the numbers)
        chapter = re.sub(r'<!--.*?-->', lambda m: '\n' * m.group(0).count('\n'), chapter, flags=re.S)

        def fail(at, said):
            failed.append('%s:%d: %s' % (shown, chapter.count('\n', 0, at) + 1, said))

        for m in re.finditer(r'<filename\b([^>]*?)(?<!/)>(.*?)</filename\s*>', chapter, re.S):
            attributes, inner = m.group(1), m.group(2)
            if attribute('role', attributes) == 'made' or '<replaceable' in inner:
                continue
            name = plain(inner)
            held['files'] += 1
            written = '<filename>%s</filename>' % name
            if not name or name.startswith(('/', '~', '%', '$')) or '..' in name.split('/'):
                fail(m.start(), '%s: no path from the root of the repository (what lies outside it, or is made by a build, says role="made")' % written)
            elif any(sign in name for sign in '*?['):
                if not glob.glob(os.path.join(ROOT, name)):
                    fail(m.start(), '%s: the pattern matches nothing in the tree' % written)
            elif name.endswith('/'):
                if not os.path.isdir(os.path.join(ROOT, name)):
                    fail(m.start(), '%s: no such directory in the tree' % written)
            elif os.path.isdir(os.path.join(ROOT, name)):
                fail(m.start(), '%s: is a directory, which is written with a slash at its end' % written)
            elif not os.path.isfile(os.path.join(ROOT, name)):
                fail(m.start(), '%s: no such file in the tree (a file a build makes, or one outside the repository, says role="made")' % written)

        for m in re.finditer(r'<(%s)\b([^>]*?)(?<!/)>(.*?)</\1\s*>' % '|'.join(NAMES), chapter, re.S):
            element, inner = m.group(1), m.group(3)
            if '<replaceable' in inner:
                continue
            name = plain(inner)
            held['names'] += 1
            # (what stands in parentheses behind a name, or between < and >, is not the name)
            bare = re.sub(r'<[^()]*>', '', re.sub(r'\(.*$', '', name)).strip()
            parts = [part for part in bare.split('.') if part]
            missing = [part for part in parts if not is_word(part)]
            if not parts:
                fail(m.start(), '<%s>%s</%s>: no name' % (element, name, element))
            elif missing:
                fail(m.start(), '<%s>%s</%s>: %s %s no word of the sources' % (
                    element, name, element, ', '.join(missing), 'is' if len(missing) == 1 else 'are'))

        for m in re.finditer(r'<envar\b([^>]*?)(?<!/)>(.*?)</envar\s*>', chapter, re.S):
            if attribute('role', m.group(1)) is not None:
                continue
            name = plain(m.group(2))
            held['variables'] += 1
            if not is_word(name):
                fail(m.start(), '<envar>%s</envar>: no word of the sources (a variable of another program says whose: role="engine")' % name)

        # a declaration quoted is a line of the sources
        for m in re.finditer(r'<programlisting\b([^>]*)>(.*?)</programlisting\s*>', chapter, re.S):
            if attribute('role', m.group(1)) != 'source':
                continue
            for line in plain_lines(m.group(2)):
                held['declarations'] += 1
                if line not in declared:
                    fail(m.start(), 'a line quoted from the sources is none of src or .github: %s' % line)

        # a program and an output shown are taken from the examples: the
        # template says so, and a chapter without one shows neither
        template = os.path.join(BOOK, 'src', os.path.relpath(os.path.abspath(path), os.path.join(BOOK, 'chapters')))
        source = None
        if os.path.isfile(template):
            with open(template, encoding='utf-8') as f:
                source = re.sub(r'<!--.*?-->', lambda c: '\n' * c.group(0).count('\n'), f.read(), flags=re.S)
        told = source if source is not None else chapter
        where = os.path.relpath(template, ROOT) if source is not None else shown
        for m in re.finditer(r'<(programlisting|screen)\b([^>]*)>(.*?)</\1\s*>', told, re.S):
            element, attributes, inner = m.group(1), m.group(2), m.group(3)
            if element == 'programlisting' and ((attribute('language', attributes) or '').lower() not in PROGRAMS or attribute('role', attributes) == 'source'):
                continue
            held['shown'] += 1
            if not re.match(r'\s*@@(file|flines|exp|lines|wexp|wlines) [^@]+@@\s*$', inner):
                what = 'a program' if element == 'programlisting' else 'what a program printed'
                failed.append('%s:%d: %s is shown that is not taken from the examples (in the template src/<name>.xml: @@file <dir>/<file>@@, @@exp <dir>/<file>@@; a line quoted from the sources says role="source")' % (
                    where, told.count('\n', 0, m.start()) + 1, what))

        for m in re.finditer(r'<programlisting\b([^>]*)>', chapter):
            language = attribute('language', m.group(1))
            held['listings'] += 1
            if language is None:
                fail(m.start(), '<programlisting> says no language (a command line is language="sh"; what a program printed is a <screen>)')
            elif known is not None and language.lower() not in known:
                fail(m.start(), '<programlisting language="%s">: no language the stylesheets know (%s)' % (language, ' '.join(sorted(known))))

        top = re.search(r'<(chapter|appendix|preface)\b([^>]*)>', chapter)
        want = os.path.splitext(os.path.basename(path))[0]
        own = attribute('xml:id', top.group(2)) if top else None
        if top is None:
            failed.append('%s: no chapter' % shown)
        elif own != want:
            fail(top.start(), '<%s xml:id="%s">: a chapter has the ID its file is named after, "%s"' % (top.group(1), own or '', want))
        for m in re.finditer(r'<section\b([^>]*)>', chapter):
            held['sections'] += 1
            name = attribute('xml:id', m.group(1))
            title = re.search(r'<title\b[^>]*>(.*?)</title\s*>', chapter[m.end():m.end() + 400], re.S)
            titled = ' ("%s")' % plain(title.group(1)) if title else ''
            if name is None:
                fail(m.start(), 'a section without an xml:id%s: its place on the pages of HTML is named after where it stands' % titled)
            elif own and not name.startswith(own + '-'):
                fail(m.start(), '<section xml:id="%s">: the ID of a section begins with its chapter\'s, "%s-"' % (name, own))

    for line in failed:
        print(line)
    if failed:
        print('names: FAIL -- %d in %d file%s' % (len(failed), len(files), '' if len(files) == 1 else 's'))
        return 1
    print('names: %d chapter%s: %d files and directories that are there, %d names and %d variables that are words of the sources, %d quoted lines that stand in the sources, %d programs and outputs taken from the examples, %d listings that say a language, %d sections with their IDs' % (
        len(files), ' holds' if len(files) == 1 else 's hold', held['files'], held['names'], held['variables'],
        held['declarations'], held['shown'], held['listings'], held['sections']))
    return 0


if __name__ == '__main__':
    sys.exit(main())
