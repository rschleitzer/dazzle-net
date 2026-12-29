# dazzle-net

A DSSSL processor for .NET. It runs DSSSL stylesheets (ISO/IEC 10179) over
SGML and XML documents with the [OpenJade](https://www.nuget.org/packages/OpenJade)
style engine — the C# port of James Clark's original — and adds two things
the original does not have: a flow object class for writing whole directory
trees, and a PDF backend.

## The books

*The dazzle-net Book* is three handbooks, in English and German, to read at
[scaly.io](https://scaly.io/dazzle-net/book/) and as PDF: **Installation**, the
**User's Guide** (the command line, generating files, pages, text, tables,
DocBook, the library; appendices with every flow object class, characteristic
and extension, and what is not here) and the **Developer's Guide**. The
stylesheets and programs they show, and what these print and set, are run and
compared again by `book/examples/run.sh`. Their sources are in `book/`;
[`book/README.md`](https://github.com/rschleitzer/dazzle-net/blob/main/book/README.md)
says how they are set.

## Packages

| Package | What it is |
|---|---|
| [Dazzle.Cli](https://www.nuget.org/packages/Dazzle.Cli) | the command-line tool `dazzle` |
| [Dazzle.Pdf](https://www.nuget.org/packages/Dazzle.Pdf) | the PDF backend as a library, with a small API |
| [Dazzle](https://www.nuget.org/packages/Dazzle) | the transformation backend with the `directory` flow object class |

All target .NET 10, have one version number and are published together, since
0.15.0. The number is in `Directory.Build.props`.

## The tool

```
dotnet tool install -g Dazzle.Cli

dazzle -t pdf -o letter.pdf -d letter.dsl letter.sgml
```

| Option | |
|---|---|
| `-t type` | what is written: `sgml` (without the option), `xml` or `pdf` |
| `-o file` | the PDF, `output.pdf` without it; nothing with the other two, whose files the stylesheet names |
| `-d file` | the stylesheet; without it the document's name with `.dsl` |
| `-c catalog` | an SGML catalog, after the one that comes with the tool |
| `-V name`, `-V name=text`, `-V '(define ...)'` | a definition that wins over the stylesheet's own: `#t`, a string, or any form of a stylesheet |
| `-h` | a list of the options |

An XML document wants the SGML declaration for XML before it, `xml.dcl` from
the tool's `sgml` directory: `dazzle -t pdf -d letter.dsl .../sgml/xml.dcl
letter.xml`. Files are read as ISO 8859-1 unless the environment says
`SP_ENCODING=utf-8`. The DTDs of the DSSSL architecture and a catalog for them
come with the tool. The environment variable `DAZZLE_FONTS` names directories
of fonts (below). The exit status is 1 where an error was reported, in the
document, the stylesheet or the output, and where a PDF would have no page;
else 0, also after a warning.

The tool holds the libraries of its own number. An older one, 0.2.0, has
neither page models nor links nor most of the extension characteristics
below, and ends with the status 0 after an error: update it with
`dotnet tool update -g Dazzle.Cli`.

## Generating files: the `directory` flow object class

OpenJade's transformation backend (`-t sgml`, `-t xml`) writes text files
through the `entity` flow object class. dazzle adds `directory`, which
creates a directory and makes the entities inside it relative to it — so a
stylesheet can lay out a whole tree of generated files, which is what makes
DSSSL usable as a code generator.

```scheme
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")
(declare-flow-object-class directory
  "UNREGISTERED::Dazzle//Flow Object Class::directory")

(make directory
  path: "generated"
  (make entity
    system-id: "Parser.cs"
    (literal "// ...")))
```

## PDF

The PDF backend sets the pages itself and writes them with
[PDFsharp](https://www.nuget.org/packages/PDFsharp), the way the PDF backend
of the Scaly port of OpenJade does: blocks flow down the page, paragraphs are
broken into lines, tables are set row by row, and the flow object tree is laid
out twice so that `current-node-page-number-sosofo` knows its page. It sets
simple page sequences with headers and footers, page sequences and column sets
of the full page model (below), paragraphs and
`paragraph-break`, display groups, boxes (their content, no border), line fields, leaders, `score`, rules,
external graphics, links to addresses outside the document and tables (spanned columns and rows, borders of the table
and its cells, header rows again on every page, tables in cells) — enough to set
a book with the DocBook print stylesheets.

An error the engine finds in the document or the stylesheet is reported with the
file and a line, which is mostly not that of the mistake but the end of the
expression or of the stylesheet; what the backend cannot set although the
language allows it is reported without a place. The tool prints the message,
writes the pages it can make and ends with status 1; the library throws a
`DssslProcessingException`. Mistakes in the stylesheet the
engine passes over are told as well, with the right place: a missing parenthesis
as an error, a name nobody defined and a characteristic or a flow object class
nobody knows as warnings, and so is a graphic that is not there.
The tool prints them; the library hands them over in `PdfResult.Warnings` or to
a function given to `GeneratePdf`, and throws for none of them. A few mistakes
are not told: a procedure called with too many or too few arguments, a `case` in
which nothing fits, a misspelt public identifier. For a `cond` in which nothing
fits the engine writes a bare line `ERROR: no matching cond clause` to the
standard error, also from a program; it is no warning, and the status stays 0.

**A document without a page is an error.** Where the stylesheet makes no page
sequence, or nothing in it can be set, the tool says so and ends with status 1,
and the library throws a `DssslProcessingException`. Before 0.15.0 the library
gave 0 bytes in the first case, without a word, and PDFsharp's
`InvalidOperationException` in the second: a program that took 0 bytes for
"nothing to print" has to be changed. A file is written only when the PDF is
there; where there is none, an older file is untouched.

The characteristics mean what ISO/IEC 10179 says, as the RTF backend of Jade has
them:

- `line-spacing` is the distance of the lines: exactly that with `min-leading: #f`
  (the initial value), at least that and the height of the line's text plus
  `min-leading` otherwise; below the placement path of a line is the descent of
  its text, or `min-post-line-spacing` where that is more, and the rest of the
  line spacing is above; with `min-pre-line-spacing` alone, that much is above
  and the rest below;
- a line area is `min-pre-line-spacing` before and `min-post-line-spacing` after
  its placement path (12.6.6.1): at the end of an area the last line needs only
  its extent down to the descent of its text, and the rest of
  `min-post-line-spacing` may lie past the end, as word processors do with the
  extra of a multiple line spacing (since 0.7.0);
- display space collapses to the larger of the space after one block and the
  space before the next, and `conditional?` space is dropped at the start of an
  area — the top of a page, a table cell;
- the cell margins are the distance between the edges of a cell and its content;
- `score` draws its line after (`'after`), through or before the text, or at a
  length below it, over the spaces too unless `score-spaces?: #f`;
- `input-whitespace-treatment: 'preserve` keeps every space, and where `lines:`
  wraps a line still breaks at them; the spaces where a line is broken for its
  width stay at the end of that line, as XSL's `suppress-at-line-break` has it,
  and do not indent the next; a tab goes to the next multiple of 36pt;
- a line breaks at a space, after a soft hyphen (which then shows) and after a
  hyphen between letters;
- a cell is placed in the column after the previous cell of its row unless its
  `column-number` says otherwise, also under a cell spanning rows;
- an external graphic takes its `scale`: `'max-uniform` (the initial value) the
  largest uniform scale within `max-width` and `max-height`, `'max` each direction
  on its own, numbers as they are; a graphic may overflow its line;
- a line field in a `score` is scored as far as its text goes, one that is
  empty or has its text at its end over its whole width;
- the backgrounds of table cells lie under the contents and borders of every
  table on the page;
- a line breaks only once it holds something: a first word wider than the line
  overflows it, and a hyphen between letters is a break also where the letters
  are in different runs;
- `break-before: 'column` and `break-after: 'column` go on in the next column of
  a column set (below), and outside one on a new page;
- a table row is as high as its cells ask, and `min-row-height` and `row-height`
  (below) are inherited: a table in a cell has the height of the row around it
  for its own rows, unless it says 0pt.

**The corrected layout.** With `(define %corrected-layout% #t)` in the stylesheet,
or `-V %corrected-layout%`, four more things are right: an inherited indent that
was written as a bare length can be computed with, a heading that goes to the next
page takes the space behind it along, one that left a column no longer counts in
its height, and a line end between two words of a `literal` is a space, where it is
nothing otherwise. It is off without that, since it can move what stands on the pages
of existing documents; a new stylesheet should have it.

Two deviations: the initial `input-whitespace-treatment` is `'collapse`, not
`'preserve`, and the initial `score-spaces?` is `#t`, not `#f`.

Header and footer parts are set as blocks across the width of the page body,
`center-` and `right-` parts aligned to the middle and the end; they stand at
`header-margin` from the top and `footer-margin` from the bottom of the page,
and without these in the middle of the margin.

Fonts are looked for in the directories `DAZZLE_FONTS` names (separated as those
of `PATH`), by the family the font file says; then in the system: on Linux in its
font directories, `/usr/share/fonts` and the others, by the family too; on macOS
in the font directories, by the names of the `.ttf` files; on Windows there are
the six families PDFsharp finds itself. On Linux a family that is not found is set
in one like it, Liberation Sans for Arial, with a warning; on macOS and Windows in
Arial, without one. A machine without any font needs one installed
(`fonts-liberation` on Debian and Ubuntu, `liberation-fonts` on Fedora and
AlmaLinux). A resolver the program sets in `GlobalFontSettings.FontResolver` goes
before all this.

From a program:

```csharp
using Dazzle.Pdf;

DssslProcessor.GeneratePdf("document.xml", "stylesheet.dsl", "document.pdf");

byte[] pdf = DssslProcessor.GeneratePdfBytes("document.xml", "stylesheet.dsl");
```

A third overload writes to a `Stream`, which need not be able to seek and stays
open. All take an optional path to an SGML catalog; without one the bundled
catalog is used. A stylesheet means the same to the library as to the tool: the
procedures of `builtins.dsl` (`map`, `cadr`, `node-list-filter` and others) are
there in both.

`GeneratePdfWithLocations` also says where the elements that have an ID (an
attribute declared `ID` in the document's DTD) begin: the page, counted from 1,
and the top of the element's first line, or of the content of its table cell,
at the left edge of the area it stands in (an indent is not counted), in points
from the top left of the page. A program that draws on the PDF
afterwards can place things relative to an element, the way word processors
anchor a frame to a paragraph:

```csharp
PdfResult result = DssslProcessor.GeneratePdfWithLocations("document.xml", "stylesheet.dsl");
PdfElementLocation where = result.Locations["intro"];   // where.Page, where.X, where.Y
```

The locations come from the marks the backend sets for every element processed
in the initial processing mode, the same marks `current-node-page-number-sosofo`
reads; an element processed only in a named mode has none, and as
a rule neither has one whose own rule makes a page sequence. The top of a first
line is below the element's `space-before`.

### The full page model

Since 0.6.0, on OpenJade 1.4.0, the backend has a part of the full page model of
ISO/IEC 10179 (12.6.4, 12.6.5): the features `page` and `multi-column`,
restricted, and not `nested-column-set`. A page model has the size of the page
and one region filled top to bottom (its origin at the lower left, y going up);
a column-set model has one column subset with its columns and `balance?`.
`page-sequence` takes `initial-page-models` and `repeat-page-models`: the k-th
page takes the k-th initial model, the pages after them go round the repeat
models. `column-set-sequence` takes `column-set-model` and the display
characteristics; its content flows down a column into the next, from the last
into the first column of the next page, and the set ends below its longest
column. Most else of the page model is an error. A `simple-page-sequence` and a
`page-sequence` may stand in one document.

```scheme
(define-page-model first
  (width 595pt) (height 842pt)
  (region (x-origin 70pt) (y-origin 56pt) (width 469pt) (height 600pt)))
(define-page-model other
  (width 595pt) (height 842pt)
  (region (x-origin 70pt) (y-origin 56pt) (width 469pt) (height 730pt)))
(define-column-set-model two
  (column-subset (column (x-origin 0pt) (width 220pt))
                 (column (x-origin 249pt) (width 220pt))
                 (balance? #t)))

(root (make page-sequence initial-page-models: (list first)
                          repeat-page-models: (list other)
        (process-children)))
(element section (make column-set-sequence column-set-model: two
                   (process-children)))
```

A column-set-sequence in a table cell, a header or a footer is an error and gives
no PDF. A `span` other than 1 in a column set is an error too; the tool sets the
paragraph in its one column all the same.

### Extension characteristics

DSSSL has no height for a table row. The backend takes it as an extension
characteristic, which a stylesheet declares and then specifies on a
`table-row` (or anything around it):

```scheme
(declare-characteristic min-row-height
  "UNREGISTERED::Dazzle//Characteristic::min-row-height" 0pt)
(declare-characteristic row-height
  "UNREGISTERED::Dazzle//Characteristic::row-height" 0pt)

(make table-row min-row-height: 20pt ...)
```

| Characteristic | Value | Meaning |
|---|---|---|
| `min-row-height` | length | a `table-row` is at least this high |
| `row-height` | length | a `table-row` is exactly this high |
| `column-set` | string | the columns a `display-group` sets its content in (deprecated: `column-set-sequence`) |
| `balance-columns?` | boolean | the columns of the group's last page are made equally long (deprecated: `balance?`) |
| `first-page-top-margin` | length | the top margin of the first page of a `simple-page-sequence` (0pt: as the others; deprecated: `page-sequence`) |
| `first-page-bottom-margin` | length | its bottom margin (0pt: as the others; deprecated: `page-sequence`) |

The last four are deprecated since 0.6.0 but still work: the full page model
above does the same in the terms of the standard. Thirteen more, for lines,
hyphenation, justified text, letters and graphics in a line, are in the appendix
*Extensions* of the User's Guide.

DSSSL sets columns in the full page model, which the backend did not have
before 0.6.0. A `display-group` that specifies `column-set` sets its content in
columns instead: the string gives, in points, the start of the first column from the
start of the area and its width, then for every further column the gap before
it and its width (`"0 240 14 241"`; one column with an offset narrows the area).
The set begins where the group begins and the space before it, content flows down
a column into the next, from the last into the first column of the next page,
and the set ends below its longest column. A paragraph's indents are measured
from its column. At the top of a column `conditional?` space is dropped as at the
top of a page. With `balance-columns?: #t` the columns of the set's last page end
at the smallest height at which the last column is not longer than the others
(the first ones are rather the longer); the document is set again for that, once
per set and height tried. A set with a column break on its last page is not
balanced. A column set in a column set, a table cell, a header or a footer is an
ordinary group.

```scheme
(declare-characteristic column-set
  "UNREGISTERED::Dazzle//Characteristic::column-set" "")
(declare-characteristic balance-columns?
  "UNREGISTERED::Dazzle//Characteristic::balance-columns?" #f)

(make display-group column-set: "0 240 14 241" balance-columns?: #t ...)
```

## License

MIT, see `LICENSE`. OpenJade and OpenSP carry the license of the original.
