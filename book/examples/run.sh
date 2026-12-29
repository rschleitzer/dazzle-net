#!/usr/bin/env bash
# book/examples/run.sh -- build dazzle-net, run every command and every
# program The dazzle-net Book shows, and hold what they print and the PDFs
# they write against what the books say. (The book is a set of three --
# Installation, the User's Guide, the Developer's Guide --, and the
# examples of all three lie here, a directory for a chapter, 21-dev for the
# whole Developer's Guide.)
#
#   book/examples/run.sh [--record] [directory ...]
#
#   DOTNET          the .NET SDK the sources are built with (default: the
#                   `dotnet` on the PATH)
#   DAZZLE_NET_BIN  a directory with the tool as it was built (dazzle,
#                   Dazzle.Pdf.dll, sgml/): it is taken, and nothing of
#                   src/ is built. Without it src/ and the files beside it are
#                   copied to a scratch directory and built there; the
#                   tree is never built in.
#
# A directory holds the examples of one chapter; the number before its
# name puts the directories in the order of the chapters:
#
#   name.cmd       a shell script a chapter shows, or shows a part of. It
#                  is run by sh in a scratch directory that holds the
#                  files and the directories of ALL the example
#                  directories side by side -- so a name is given once in
#                  all of them --, with the tool as `dazzle` on the PATH,
#                  the directory of the SGML files that come with it in
#                  DAZZLE_SGML, and the root of this repository, to be
#                  read, in DAZZLE_NET_ROOT.
#   name.cs        a C# program (top-level statements will do). It is
#                  compiled in a project of its own against the libraries
#                  built from src/pdf and src/lib, and run there without
#                  arguments, in the same scratch directory.
#   expected/      what the directory gave:
#     name.out       what name.cmd or name.cs wrote to the standard output
#                    and to the standard error, in the order it came. In
#                    it the scratch directory is `.`, the directory of
#                    the tool `<tool>`, that of a compiled program
#                    `<program>`, the repository `<root>`
#     file.pdf.facts what book/tools/pdfcheck.py says of a PDF that was
#                    written: its pages, fonts, text with its places,
#                    lines, images, links. No two runs write the same
#                    bytes (a date is in them), so the bytes are not held
#
# A PDF that has its facts in expected/ and is written by no example of its
# directory any more is a failure as well: an example can end well without
# writing it. (Not asked where an example of the
# directory was skipped or failed.) So is an expected/name.out without its
# name.cmd or name.cs.
#
# In a script or a program a line may say more (behind `#`, or `//`):
#
#   # needs: network     it is SKIPPED by name where that is not there:
#   # needs: outfit      network -- nuget.org answers; outfit -- the
#                        script that lays the outfit for DocBook, named
#                        by DAZY_OUTFIT or in a dazy checkout beside this
#                        one (../dazy/docbook/outfit.py); the script finds
#                        it in DAZY_OUTFIT
#   # facts: brief       the PDFs it writes are held by the short facts
#                        (pdfcheck.py --brief): for a long document
#
# Each must end with status 0: a command whose status is shown says it
# itself, `echo "[exit $?]"`. Nothing is read from the standard input, and
# what does not end in 120 seconds is stopped. Programs run without a
# culture (DOTNET_SYSTEM_GLOBALIZATION_INVARIANT), so a number is written
# alike on every machine.
#
# The PDFs are set in the fonts of macOS (Arial, Times New Roman, Courier
# New from its font directories): elsewhere the facts are not held, and a
# line says so.
#
# --record writes expected/ anew from what is given now: for looking at
# with a diff after the program changed, not for making a failure go away.
# A chapter made from a template takes its listings from here
# (book/tools/build.py): after --record, build the chapters again.
#
# Needs the .NET SDK, python3, and for the first build nuget.org.

HERE="$(cd "$(dirname "$0")" && pwd)"
ROOT="$(cd "$HERE/../.." && pwd)"
RECORD=
if [ "${1:-}" = "--record" ]; then RECORD=1; shift; fi

if [ $# -gt 0 ]; then
  dirs=()
  for d in "$@"; do
    d="$(basename "$d")"
    if [ ! -d "$HERE/$d" ]; then echo "examples: no directory $d" >&2; exit 2; fi
    dirs+=("$HERE/$d")
  done
else
  dirs=("$HERE"/[0-9][0-9]-*)
fi

DOTNET="$(command -v "${DOTNET:-dotnet}" 2> /dev/null)"
[ -n "$DOTNET" ] || { echo "examples: no dotnet on the PATH: install the .NET SDK (https://dot.net) or set DOTNET" >&2; exit 2; }
case "$DOTNET" in /*) ;; *) DOTNET="$PWD/$DOTNET" ;; esac
PYTHON="$(command -v python3 2> /dev/null)"
[ -n "$PYTHON" ] || { echo "examples: no python3, which holds the time and reads the PDFs" >&2; exit 2; }
# (where the runtime lies, for a program that is started by itself: beside
# the dotnet a link on the PATH leads to)
DOTNET_ROOT="${DOTNET_ROOT:-$(dirname "$("$PYTHON" -I -c 'import os, sys; print(os.path.realpath(sys.argv[1]))' "$DOTNET")")}"
export DOTNET_ROOT DOTNET_CLI_UI_LANGUAGE=en DOTNET_CLI_TELEMETRY_OPTOUT=1 DOTNET_NOLOGO=1
export DOTNET_SKIP_FIRST_TIME_EXPERIENCE=1 DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1
export MSBUILDDISABLENODEREUSE=1
unset SGML_CATALOG_FILES SGML_SEARCH_PATH SP_ENCODING SP_CHARSET_FIXED SP_SYSTEM_CHARSET SP_BCTF DAZZLE_FONTS

FACTS=1
[ "$(uname)" = Darwin ] || { FACTS=; echo "examples: not macOS -- a PDF is set in other fonts here or in none: its facts are not held"; }

# (the directory as the system says it: what a program prints has no other)
WORK="$(cd "$(mktemp -d)" && pwd -P)"
trap 'chmod -R u+w "$WORK" 2> /dev/null; rm -rf "$WORK"' EXIT

# ---- the tool
if [ -n "${DAZZLE_NET_BIN:-}" ]; then
  TOOL="$(cd "$DAZZLE_NET_BIN" 2> /dev/null && pwd -P)"
  for f in dazzle dazzle.dll Dazzle.Pdf.dll sgml/catalog; do
    [ -f "$TOOL/$f" ] || { echo "examples: DAZZLE_NET_BIN is no directory with the tool: no $f in $DAZZLE_NET_BIN" >&2; exit 2; }
  done
else
  TOOL="$WORK/tool"
  mkdir "$WORK/tree"
  # (without what a build in the tree itself left)
  ( cd "$ROOT" && tar -c -f - --exclude bin --exclude obj src Directory.Build.props Dazzle.sln README.md ) | tar -x -f - -C "$WORK/tree"
  "$DOTNET" build "$WORK/tree/src/cli/Dazzle.Cli.csproj" -c Release -o "$TOOL" > "$WORK/build.log" 2>&1 \
    || { echo "examples: FAIL -- src/ is not built: $(grep -m1 'error' "$WORK/build.log")"; exit 1; }
fi

# ---- what every example finds: the files of all chapters, side by side
BASE="$WORK/base"
mkdir "$BASE" "$WORK/bin" "$WORK/cs"
printf '#!/bin/sh\nexec "%s/dazzle" "$@"\n' "$TOOL" > "$WORK/bin/dazzle"
chmod +x "$WORK/bin/dazzle"
for d in "$HERE"/[0-9][0-9]-*/; do
  for f in "$d"*; do
    name="$(basename "$f")"
    [ -e "$f" ] && [ "$name" != expected ] || continue
    if [ -e "$BASE/$name" ]; then echo "examples: FAIL -- two directories have $name: the files of all lie side by side"; exit 1; fi
    cp -R "$f" "$BASE/$name"
  done
done
export PATH="$WORK/bin:$PATH" DAZZLE_SGML="$TOOL/sgml" DAZZLE_NET_ROOT="$ROOT"

DAZY_OUTFIT="${DAZY_OUTFIT:-$ROOT/../dazy/docbook/outfit.py}"
case "$DAZY_OUTFIT" in /*) ;; *) DAZY_OUTFIT="$PWD/$DAZY_OUTFIT" ;; esac
export DAZY_OUTFIT

pass=0; fail=0; skip=0; left=""; failures=()

# limited <file for what it writes> <command ...>: run in BASE, stopped
# with all it started after 120 seconds (status 124)
limited() {
  "$PYTHON" -I -c '
import os, signal, subprocess, sys
with open(sys.argv[1], "wb") as out:
    p = subprocess.Popen(sys.argv[3:], cwd=sys.argv[2], stdin=subprocess.DEVNULL,
                         stdout=out, stderr=subprocess.STDOUT, start_new_session=True)
    try:
        status = p.wait(120)
    except subprocess.TimeoutExpired:
        os.killpg(p.pid, signal.SIGKILL)
        p.wait()
        status = 124
sys.exit(status if status >= 0 else 128 - status)' "$1" "$BASE" "${@:2}"
}

# plain <file>: without what is this run's or this machine's alone
plain() {
  "$PYTHON" -I -c '
import sys
b = open(sys.argv[1], "rb").read()
for k in range(2, len(sys.argv), 2):
    b = b.replace(sys.argv[k].encode(), sys.argv[k + 1].encode())
open(sys.argv[1], "wb").write(b)' "$1" "$BASE" . "$WORK/cs/program" "<program>" "$TOOL" "<tool>" "$WORK" "<scratch>" "$ROOT" "<root>"
}

# held <directory> <name in expected/> <file with what was given>
held() {
  if [ -n "$RECORD" ]; then mkdir -p "$1/expected"; cp "$3" "$1/expected/$2"; return 0; fi
  [ -f "$1/expected/$2" ] && cmp -s "$3" "$1/expected/$2"
}

# differs <directory> <name in expected/> <file>: the first lines that do
differs() {
  if [ -f "$1/expected/$2" ]; then diff "$1/expected/$2" "$3" | sed -n '2,5p' | tr '\n' ' '; else echo "there is no expected/$2 (--record writes it)"; fi
}

# the PDFs that lie there, each with the sum of its bytes
lying() { ( cd "$BASE" && find . -name '*.pdf' -type f | sort | while read -r p; do echo "$p $(cksum < "$p")"; done ); }

# pdfs <directory> <name> <"--brief" or nothing>: those written or changed since `lying > before`
pdfs() {
  local f given
  [ -n "$FACTS" ] || return 0
  lying > "$WORK/after"
  grep -v -x -F -f "$WORK/before" "$WORK/after" | sed 's/ [0-9]* [0-9]*$//' > "$WORK/written"
  while read -r f; do
    given="$(basename "$f").facts"
    echo "$given" >> "$WORK/given"
    if ! "$PYTHON" -I "$ROOT/book/tools/pdfcheck.py" $3 "$BASE/$f" > "$WORK/facts" 2>&1; then
      failures+=("$2: $(sed "s|$BASE/||" "$WORK/facts" | head -1)"); return 1
    fi
    if ! held "$1" "$given" "$WORK/facts"; then
      failures+=("$2: $f is not what the book describes: $(differs "$1" "$given" "$WORK/facts")"); return 1
    fi
  done < "$WORK/written"
  return 0
}

for dir in "${dirs[@]}"; do
  : > "$WORK/given"; before=$((fail + skip))
  for f in "$dir"/*.cmd "$dir"/*.cs; do
    [ -f "$f" ] || continue
    file="$(basename "$f")"
    name="${file%.*}"
    shown="$(basename "$dir")/$file"
    lack=""
    for need in $(sed -n 's/^# needs: *//p; s/^\/\/ needs: *//p' "$f" | sort -u | tr ',\n' '  '); do
      case "$need" in
        network) "$PYTHON" -I -c 'import urllib.request; urllib.request.urlopen("https://api.nuget.org/v3/index.json", timeout=15)' > /dev/null 2>&1 || lack="$lack no nuget.org;" ;;
        outfit) [ -f "$DAZY_OUTFIT" ] || lack="$lack no outfit for DocBook (DAZY_OUTFIT);" ;;
        *) lack="$lack an unknown need \"$need\";" ;;
      esac
    done
    if [ -n "$lack" ]; then skip=$((skip+1)); echo "SKIP $shown ($(echo "$lack" | sed 's/^ //; s/;$//'))"; continue; fi
    brief=""
    if grep -q -E '^(#|//) facts: brief' "$f"; then brief="--brief"; fi
    lying > "$WORK/before"
    case "$file" in
      *.cmd) limited "$WORK/out" sh "$file"; rc=$? ;;
      *.cs)
        # (the libraries as they were built, all that lie beside the tool
        # but the tool itself: a project that names those of src/ gets the
        # same, and builds them again)
        P="$WORK/cs/program"
        rm -rf "$WORK/cs/program"
        mkdir "$P"
        cp "$f" "$P/$file"
        cat > "$P/$name.csproj" <<PROJECT
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <OutputType>Exe</OutputType>
    <AssemblyName>$name</AssemblyName>
    <TargetFramework>net10.0</TargetFramework>
    <ImplicitUsings>enable</ImplicitUsings>
  </PropertyGroup>
  <ItemGroup>
    <Reference Include="$TOOL/*.dll" Exclude="$TOOL/dazzle.dll" />
    <None Include="$TOOL/sgml/*" CopyToOutputDirectory="PreserveNewest" LinkBase="sgml" />
  </ItemGroup>
</Project>
PROJECT
        if ! "$DOTNET" build "$P/$name.csproj" -c Release -o "$P/out" > "$WORK/build.log" 2>&1; then
          fail=$((fail+1)); failures+=("$shown does not compile: $(grep -m1 'error' "$WORK/build.log" | sed "s|$P/||g")"); continue
        fi
        limited "$WORK/out" "$P/out/$name"; rc=$?
        ;;
    esac
    plain "$WORK/out"
    if [ "$rc" = 124 ]; then fail=$((fail+1)); failures+=("$shown does not end: stopped after 120 seconds"); continue; fi
    if [ "$rc" != 0 ]; then fail=$((fail+1)); failures+=("$shown ends with status $rc: $(tail -1 "$WORK/out")"); continue; fi
    ok=1
    held "$dir" "$name.out" "$WORK/out" || { ok=; failures+=("$shown: what it prints is not what the book shows: $(differs "$dir" "$name.out" "$WORK/out")"); }
    pdfs "$dir" "$shown" "$brief" || ok=
    if [ -n "$ok" ]; then pass=$((pass+1)); else fail=$((fail+1)); fi
  done
  # what lies in expected/ and is given by nothing any more
  whole=""; if [ -n "$FACTS" ] && [ $((fail + skip)) = "$before" ]; then whole=1; fi
  for f in "$dir"/expected/*; do
    file="$(basename "$f")"
    case "$file" in
      *.out) if [ ! -f "$dir/${file%.out}.cmd" ] && [ ! -f "$dir/${file%.out}.cs" ]; then fail=$((fail+1)); failures+=("$(basename "$dir")/expected/$file: there is no example of that name"); fi ;;
      *.facts) if [ -n "$whole" ] && ! grep -q -x -F "$file" "$WORK/given"; then left="$left $file"; fi ;;
    esac
  done
  for file in $left; do fail=$((fail+1)); failures+=("$(basename "$dir")/expected/$file: no example writes that PDF any more"); done
  left=""
done

if [ -n "$RECORD" ]; then echo "examples: recorded -- $pass programs and commands; build the chapters again (book/tools/build.py)"; fi
echo "examples: $pass PASS, $fail FAIL, $skip SKIP"
for x in "${failures[@]+"${failures[@]}"}"; do echo "  $x"; done
[ "$fail" = 0 ]
