# The worked change: a copy of the sources, the change, a build of the
# copy, and the same page by the tool before and after.
set -e
mkdir dev-change-tree
(cd "$DAZZLE_NET_ROOT" && tar -c -f - --exclude bin --exclude obj src Directory.Build.props README.md) |
  tar -x -f - -C dev-change-tree
patch -s -p1 -d dev-change-tree < dev-change-last-line.diff
dotnet build dev-change-tree/src/cli -c Release -o dev-change-tool > dev-change-build.log

facts() { python3 -I "$DAZZLE_NET_ROOT/book/tools/pdfcheck.py" "$1"; }
dazzle -t pdf -o dev-change-before.pdf -d dev-change-last-line.dsl \
  "$DAZZLE_SGML/xml.dcl" dev-engine.xml
dotnet dev-change-tool/dazzle.dll -t pdf -o dev-change-after.pdf -d dev-change-last-line.dsl \
  "$DAZZLE_SGML/xml.dcl" dev-engine.xml
facts dev-change-before.pdf > dev-change-before.txt
facts dev-change-after.pdf > dev-change-after.txt
diff dev-change-before.txt dev-change-after.txt || true
