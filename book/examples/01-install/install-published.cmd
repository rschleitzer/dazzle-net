# The published tool 0.2.0 and the tool of this tree, on the same files.
# needs: network
export NUGET_PACKAGES="$PWD/nuget"
dotnet tool install Dazzle.Cli --version 0.2.0 --tool-path published > install.log || cat install.log
# (it asks for the runtime 10.0.13; it is run here with the newest 10.0 there is)
runtime=$(dotnet --list-runtimes | sed -n 's/^Microsoft.NETCore.App \(10\.0\.[0-9]*\) .*/\1/p' | sort -t . -k 3 -n | tail -1)
program=published/.store/dazzle.cli/0.2.0/dazzle.cli/0.2.0/tools/net10.0/any/dazzle.dll

for sheet in install-pages install-columns install-link; do
  echo "== $sheet.dsl, published"
  dotnet exec --fx-version "$runtime" "$program" -t pdf -o "$sheet-0.2.0.pdf" -d "$sheet.dsl" "$DAZZLE_SGML/xml.dcl" install-letter.xml
  echo "[exit $?]"
  test -s "$sheet-0.2.0.pdf" || echo "no PDF"
  echo "== $sheet.dsl, this tree"
  dazzle -t pdf -o "$sheet.pdf" -d "$sheet.dsl" "$DAZZLE_SGML/xml.dcl" install-letter.xml
  echo "[exit $?]"
  test -s "$sheet.pdf" || echo "no PDF"
done
