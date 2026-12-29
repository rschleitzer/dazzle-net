# The dazzle-net Book

Three books in one DocBook 5.2 set, `dazzle-net-book.xml`:

| book | ID | chapters |
|---|---|---|
| Installation | `book-install` | `install-*` |
| User's Guide | `book-user` | `first` to `library`, the appendices `ref-*` and `not-here` |
| Developer's Guide | `book-developer` | `dev-*` |

The same set in German, *Das dazzle-net-Buch*, is `dazzle-net-book.de.xml`.

- `chapters/` -- a file for each chapter, named after its ID. These are what
  is set. The German ones are in `chapters/de/`.
- `src/` -- the templates of the chapters that show programs, stylesheets or
  output. Such a chapter is changed HERE and built:
  `python3 book/tools/build.py`. The German ones, in `src/de/`, take the same
  files and outputs in the same order.
- `examples/` -- the programs, stylesheets and commands behind what the books
  show, a directory for a chapter or for several (`21-dev` for the whole
  Developer's Guide),
  with what each printed and the facts of the PDFs it wrote in `expected/`.
  `examples/run.sh` builds dazzle-net in a scratch directory, runs them all
  and compares; `--record` writes what they give now.
- `tools/` -- `build.py` (chapters from templates; `--check` runs the checks),
  `names.py` (every file, name, variable, listing and ID of the chapters held
  against the repository), `languages.py` (the German set held against the
  English one: chapters, IDs, listings), `pdfcheck.py` (reads a PDF and says
  what is in it, and where on the page), `set.sh` (sets the books).
- `style/` -- the stylesheets of the books, a few lines each over those of
  the outfit.

A change to an English chapter is made in the German chapter of the same
name in the same commit.

## Checking

```sh
python3 book/tools/build.py --check      # templates, names, IDs
book/examples/run.sh                     # the examples (needs the .NET SDK)
xmllint --noout --valid book/dazzle-net-book.xml book/dazzle-net-book.de.xml    # needs the outfit in book/docbook
```

The facts of the PDFs are those of the fonts of macOS; elsewhere `run.sh`
compares what is printed and leaves them out.

## Setting

```sh
DAZZLE=<dazzle> book/tools/set.sh pdf  <out-dir>
DAZZLE=<dazzle> SET_PDFS=. book/tools/set.sh html <out-dir>
DAZZLE=<dazzle> book/tools/set.sh pdf  <out-dir> de    # the German books, into <out-dir>/de
```

`<dazzle>` is the engine these books are set by:
[dazzle, the port to Scaly](https://github.com/rschleitzer/dazzle). The
command this repository makes has the same name and does not set them.

The names are the same in both languages, and every page leads at its head
to the same page in the other (`SET_ALTERNATES=no` sets pages without).

The books want the outfit for DocBook that dazy brings, version 16 or newer
(the link to the other language). The outfit is not in this repository. Lay a
copy with

```sh
python3 <dazy>/docbook/outfit.py book/docbook
```

(`.gitignore` keeps it out), or let `set.sh` lay one for a run: it takes the
script the variable `OUTFIT` names where that is set, else `book/docbook`
where that is there, else `../dazy/docbook/outfit.py` beside this repository.
The head of `tools/set.sh` says the rest: a language, `-V`,
`SET_PDF_PREFIX`, `SET_PDF_SUFFIX`, `SET_FONTS`.

The last chapter of the Developer's Guide, `chapters/dev-books.xml`, says all
of this in full, with the rules a chapter keeps.
